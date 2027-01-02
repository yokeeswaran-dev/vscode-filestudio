// The PowerPoint editor in the real webview with the real host and engine (pptx-host.js): text, formats, notes, objects,
// slides, tables, find and replace, undo, save and reopen. `saved` reads the file on the disk with a second engine.
'use strict';
const assert = require('node:assert/strict');
const JSZip = require('jszip');
const H = require('./harness');
const { pptxEditHost } = require('./pptx-host');
const { T, token, waitFor } = require('../host/load-host');

const S = (n) => `ppt/slides/slide${n}.xml`;

/** Opens a deck in the editor. `opts.slide`: the slide to show (from 1). */
const edit = async (h, opts, fn) => {
  const host = await pptxEditHost('deck.pptx', opts.bytes ?? H.sample('sample.pptx'), opts);
  try {
    await h.use(host, { width: 1200, height: 800, before: host.before, ...opts }, async (v) => {
      await v.page.click('.pptx-mode-btn[data-mode="edit"]');
      await v.page.waitForSelector('.pptx-editing');
      await v.settle();
      if (opts.slide > 1) await go(v, opts.slide);
      await fn(v, host);
      await calm(v);
      if (!opts.refusals) assert.deepEqual(host.refused(), [], 'no edit is refused');
    });
  } finally {
    host.dispose();
  }
};

const press = async (v, keys) => {
  const list = keys.split('+');
  const key = list.pop() || '+';
  for (const k of list) await v.page.keyboard.down(k);
  await v.page.keyboard.press(key);
  for (const k of list.reverse()) await v.page.keyboard.up(k);
};
/** Until typed text and arrow keys are sent (they wait for a pause) and every answer is shown. */
const calm = async (v) => {
  await v.settle();
  await v.after(700);
  await v.settle();
  await v.settle();
};
const until = async (check) => {
  for (let i = 0; i < 300 && !check(); i++) await new Promise((r) => setTimeout(r, 20));
};
const go = async (v, n) => {
  await v.eval((n) => {
    const box = document.querySelector('.pptx-page-input');
    box.focus();
    box.value = String(n);
    box.dispatchEvent(new KeyboardEvent('keydown', { key: 'Enter', bubbles: true, cancelable: true }));
  }, n);
  await v.settle();
  await v.page.focus('.pptx-stage');
  await v.settle();
};
/** The place of a drawn shape (or a cell of it) on the screen. */
const place = (v, id, cell) =>
  v.eval((id, cell) => {
    const el = document.querySelector(`.pptx-frame [data-shape="${id}"]${cell ? ` [data-cell="${cell}"]` : ''}`);
    const r = el.getBoundingClientRect();
    return { x: r.x, y: r.y, w: r.width, h: r.height, cx: r.x + r.width / 2, cy: r.y + r.height / 2 };
  }, id, cell ?? null);
const click = async (v, id, cell) => {
  const r = await place(v, id, cell);
  await v.page.mouse.click(r.cx, r.cy);
  await v.settle();
};
const selected = (v) => v.eval(() => [...document.querySelectorAll('.pptx-overlay .pptx-sel')].map((el) => el.dataset.id));
/** Selects a shape and opens its text; the caret is at the end. */
const open = async (v, id, cell) => {
  if (!(await selected(v)).includes(id) || cell) await click(v, id, cell);
  await v.page.focus('.pptx-stage');
  await press(v, 'F2');
  await v.page.waitForSelector(`.pptx-frame [data-shape="${id}"] .pptx-editor`);
  await v.settle();
};
/** The text the slide shows for a shape. */
const shown = (v, id) => v.eval((id) => [...document.querySelectorAll(`.pptx-frame [data-shape="${id}"] p`)].map((p) => p.innerText.replace(/\u00a0/g, ' ').replace(/\n$/, '')), id);
const tool = async (v, key) => {
  await v.page.click(`.pptx-tool-${key}`);
  await v.frames(1);
};
const choose = async (v, label) => {
  await v.eval((label) => {
    const item = [...document.querySelectorAll('.pptx-menu [role^="menuitem"]')].find((x) => (x.getAttribute('aria-label') || x.textContent).trim().startsWith(label));
    if (!item) throw new Error(`no "${label}" in the menu: ${document.querySelector('.pptx-menu')?.innerText}`);
    item.click();
  }, label);
  await v.settle();
};

/** Pastes `data` (type: text) where the focus is. */
const paste = (v, data) =>
  v.eval((data) => {
    const dt = new DataTransfer();
    for (const [type, text] of Object.entries(data)) dt.setData(type, text);
    document.activeElement.dispatchEvent(new ClipboardEvent('paste', { clipboardData: dt, bubbles: true, cancelable: true }));
  }, data);

/** Reads the file on the disk: `text(slide, shape, cell)`, `runs`, `shapes(slide)`, `notes(slide)`, `slides`, `xml(part)`. */
async function saved(host) {
  const bytes = await host.file();
  const zip = await JSZip.loadAsync(bytes);
  const engine = await H.renderer('pptx').openPptxEngine(new Uint8Array(bytes), { fileName: 'deck.pptx', log() {} });
  const read = (query) => engine.read(query);
  const paragraphs = async (slide, shape, cell) => (await read({ kind: 'text', slide, shape, ...(cell ? { cell } : {}) })).paragraphs;
  return {
    paragraphs,
    text: async (...at) => (await paragraphs(...at)).map((p) => p.text).join('\n'),
    shapes: async (slide) => (await read({ kind: 'slide', slide })).shapes,
    shape: async (slide, id) => (await read({ kind: 'slide', slide })).shapes.find((x) => x.id === id),
    notes: async (slide) => (await read({ kind: 'notes', slide })).text,
    slides: engine.model().slides,
    xml: (part) => zip.file(part).async('string'),
  };
}

H.suite('pptx editor: new objects (S8-S12)', ({ test }) => {
  test('insert a table: size in a dialog, then type into it; undo takes it away; Escape cancels', (h) =>
    edit(h, {}, async (v, host) => {
      await tool(v, 'shapes');
      await choose(v, 'Table…');
      assert.equal(await v.eval(() => document.activeElement.getAttribute('aria-label')), 'Columns');
      await v.page.keyboard.type('2');
      await press(v, 'Tab');
      await v.page.keyboard.type('99');
      await press(v, 'Enter');
      assert.equal(await v.eval(() => !!document.querySelector('.pptx-dialog')), true, '99 rows are too many');
      await press(v, 'Control+A');
      await v.page.keyboard.type('5');
      await press(v, 'Enter');
      await calm(v);
      const table = await v.eval(() => {
        const el = document.querySelector('.pptx-stage .pptx-table');
        return [el.querySelectorAll('tr').length, el.querySelectorAll('td').length, !!document.querySelector('.pptx-sel')];
      });
      assert.deepEqual(table.slice(0, 2), [5, 10]);
      assert.equal(host.ops().at(-1).kind, 'tableCreate');
      await press(v, 'Enter');
      await v.page.keyboard.type('First');
      await press(v, 'Tab');
      await v.page.keyboard.type('Second');
      await press(v, 'Escape');
      await calm(v);
      assert.match(await v.eval(() => document.querySelector('.pptx-stage .pptx-table').textContent.replace(/\s+/g, ' ')), /First.*Second/);
      await tool(v, 'shapes');
      await choose(v, 'Table…');
      const steps = host.done.length;
      await press(v, 'Escape');
      await calm(v);
      assert.equal(host.done.length, steps);
    }));

  test('table: letters, Tab, Backspace, Enter and Escape typed before a cell is open keep their order', (h) =>
    edit(h, {}, async (v) => {
      await tool(v, 'shapes');
      await choose(v, 'Table…');
      await press(v, 'Enter');
      await calm(v);
      await press(v, 'Enter');
      await calm(v);
      // All keys in one task: no cell can open between them.
      await v.eval(() => {
        const key = (key, shiftKey = false) => document.activeElement.dispatchEvent(new KeyboardEvent('keydown', { key, shiftKey, bubbles: true, cancelable: true }));
        key('Tab');
        for (const k of ['o', 'n', 'x', 'Backspace', 'e', 'Tab', 't', 'w', 'o', 'Enter', '2', 'Tab', 'Tab', 'e', 'n', 'd', 'Escape']) key(k);
      });
      await calm(v);
      await calm(v);
      assert.deepEqual(await v.eval(() => [...document.querySelectorAll('.pptx-stage .pptx-table td')].slice(0, 6).map((x) => x.innerText.trim())), ['', 'one', 'two\n\n2', '', 'end', '']);
      assert.equal(await v.eval(() => !!document.querySelector('.pptx-stage .pptx-editor[contenteditable]')), false);
    }));

  /** All keys in one task: nothing can open between them. */
  const atOnce = (v, keys) =>
    v.eval((keys) => {
      // 'on': the page leaves the key to VS Code.
      return keys.map((k) => (document.activeElement.dispatchEvent(new KeyboardEvent('keydown', { key: k.replace(/^(Shift|Control)\+/, ''), shiftKey: k.startsWith('Shift+'), ctrlKey: k.startsWith('Control+'), bubbles: true, cancelable: true })) ? 'on' : 'stopped'));
    }, keys);
  const cells = (v) => v.eval(() => [...document.querySelectorAll('.pptx-stage .pptx-table tr')].map((tr) => [...tr.querySelectorAll('td')].map((x) => x.innerText.trim()).join('|')));
  /** A table of 2 × 2 cells, the text of the first cell is open. */
  const small = async (v) => {
    await tool(v, 'shapes');
    await choose(v, 'Table…');
    await v.page.keyboard.type('2');
    await press(v, 'Tab');
    await press(v, 'Control+A');
    await v.page.keyboard.type('2');
    await press(v, 'Enter');
    await calm(v);
    await press(v, 'Enter');
    await calm(v);
    await v.page.keyboard.type('a');
  };

  test('table: letters typed while Tab behind the last cell adds a new row are in the new row', (h) =>
    edit(h, {}, async (v, host) => {
      await small(v);
      await atOnce(v, ['Tab', 'b', 'Tab', 'c', 'Tab', 'd', 'Tab', 'e', 'f', 'Tab', 'g', 'Escape']);
      await calm(v);
      await calm(v);
      await calm(v);
      const start = await cells(v);
      assert.deepEqual(start, ['a|b', 'c|d', 'ef|g']);
      // The new row while the host is slow: one letter after the other.
      await press(v, 'Enter');
      await calm(v);
      host.slow = 250;
      await press(v, 'Tab');
      for (const k of ['x', 'y', 'z']) {
        await v.page.keyboard.press(k);
        await v.after(60);
      }
      host.slow = 0;
      await calm(v);
      await calm(v);
      await press(v, 'Escape');
      await calm(v);
      assert.deepEqual(await cells(v), ['a|b', 'c|d', 'ef|g', 'xyz|']);
      assert.equal(host.ops().filter((op) => op.kind === 'tableInsert').length, 2);
    }));

  for (const [name, leave, sel] of [
    ['a click on another object', (v) => click(v, '2'), true],
    ['another slide', (v) => go(v, 2)],
    ['the end of Edit', (v) => v.page.click('.pptx-mode-btn[data-mode="preview"]')],
    ['a save', (v, host) => host.save()],
    ['a new shape', async (v) => {
      await tool(v, 'shapes');
      await choose(v, 'Rectangle');
    }],
  ]) {
    test(`table: nothing typed is lost by ${name} while a cell or a new row opens`, (h) =>
      edit(h, {}, async (v, host) => {
        await small(v);
        const id = (await selected(v))[0];
        await atOnce(v, ['Tab']);
        await calm(v);
        await v.page.keyboard.type('b');
        host.slow = 300;
        await atOnce(v, ['Tab', 'c', 'Tab', 'd', 'Shift+Tab', 'C', 'Tab', 'D', 'Tab', 'e']);
        await leave(v, host);
        host.slow = 0;
        await calm(v);
        await calm(v);
        if (sel) assert.deepEqual(await selected(v), ['2'], 'the clicked object stays selected');
        const file = await saved(host);
        const text = [];
        for (let r = 0; r < 3; r++) for (let c = 0; c < 2; c++) text.push(await file.text(S(1), id, [r, c]));
        assert.deepEqual(text, ['a', 'b', 'C', 'D', 'e', '']);
      }));
  }

  test('sections: add, rename, move, remove and delete; slides go over their borders by key and by drag', (h) =>
    edit(h, {}, async (v, host) => {
      const heads = () => v.eval(() => [...document.querySelectorAll('.pptx-section')].sort((a, b) => a.offsetTop - b.offsetTop).map((x) => [x.querySelector('.pptx-section-name').textContent, Number(x.querySelector('.pptx-section-count').textContent)]));
      const menu = async (n) => {
        const r = await v.eval((n) => {
          const r = document.querySelectorAll('.pptx-section')[n].getBoundingClientRect();
          return { x: r.x + 20, y: r.y + 10 };
        }, n);
        await v.page.mouse.click(r.x, r.y, { button: 'right' });
        await v.frames(1);
      };
      const order = async () => (await saved(host)).slides.map((x) => x.id);
      const all = await order();
      const n = all.length;
      assert.deepEqual(await heads(), []);
      await v.page.click('.pptx-thumb[data-index="2"]');
      await v.settle();
      await press(v, 'Shift+F10');
      await choose(v, 'Section…');
      await choose(v, 'Add section here…');
      await v.page.keyboard.type('Results <b>');
      await press(v, 'Enter');
      await calm(v);
      assert.deepEqual(await heads(), [['Default Section', 2], ['Results <b>', n - 2]]);
      assert.match(await v.eval(() => document.querySelector('.pptx-thumb[data-index="2"]').getAttribute('aria-label')), /^Slide 3.*Start of the section Results <b>$/);
      // Nothing lies over another: names and slides one below the other.
      const boxes = await v.eval(() => [...document.querySelectorAll('.pptx-section, .pptx-thumb-pic')].map((x) => x.getBoundingClientRect()).sort((a, b) => a.top - b.top).map((r) => [r.top, r.bottom]));
      for (let i = 1; i < boxes.length; i++) assert.ok(boxes[i][0] >= boxes[i - 1][1], `${JSON.stringify(boxes)} ${i}`);
      await menu(1);
      await choose(v, 'Rename section…');
      await v.page.keyboard.type('End');
      await press(v, 'Enter');
      await calm(v);
      // Alt+Up at the border: first into the section above, then on.
      await v.page.focus('.pptx-thumbs');
      await press(v, 'Alt+ArrowUp');
      await calm(v);
      assert.deepEqual([await heads(), await order()], [[['Default Section', 3], ['End', n - 3]], all]);
      await press(v, 'Alt+ArrowDown');
      await calm(v);
      assert.deepEqual([await heads(), await order()], [[['Default Section', 2], ['End', n - 2]], all]);
      // Dragged under the name of the section.
      const drag = async (from, to) => {
        await v.page.mouse.move(from.x, from.y);
        await v.page.mouse.down();
        await v.page.mouse.move(to.x, to.y - 5);
        await v.page.mouse.move(to.x, to.y);
        await v.frames(2);
        await v.page.mouse.up();
        await calm(v);
      };
      const box = (sel) => v.eval((sel) => {
        const r = document.querySelector(sel).getBoundingClientRect();
        return { x: r.x + 60, y: r.y + r.height / 2, bottom: r.bottom };
      }, sel);
      const head = await box('.pptx-section[data-section="1"]');
      await drag(await box('.pptx-thumb[data-index="0"]'), { x: head.x, y: head.bottom + 3 });
      assert.deepEqual([await heads(), (await order()).slice(0, 3)], [[['Default Section', 1], ['End', n - 1]], [all[1], all[0], all[2]]]);
      // A click on the name selects the slides.
      await v.page.click('.pptx-section[data-section="1"]');
      await v.settle();
      assert.equal(await v.eval(() => document.querySelector('.pptx-thumb-current').dataset.index), '1');
      assert.equal(await v.eval(() => document.querySelector('.pptx-thumb[data-index="0"]').getAttribute('aria-selected')), 'false');
      assert.equal(await v.eval(() => document.querySelector('.pptx-thumb[data-index="2"]').getAttribute('aria-selected')), 'true');
      await menu(0);
      await choose(v, 'Move section down');
      await calm(v);
      assert.deepEqual([await heads(), (await order()).at(-1)], [[['End', n - 1], ['Default Section', 1]], all[1]]);
      await host.undo();
      await calm(v);
      assert.deepEqual(await heads(), [['Default Section', 1], ['End', n - 1]]);
      await menu(0);
      await choose(v, 'Delete section and 1 slide');
      await calm(v);
      assert.deepEqual([await heads(), (await order()).length], [[['End', n - 1]], n - 1]);
      // The Preview shows them too.
      await v.page.click('.pptx-mode-btn[data-mode="preview"]');
      await calm(v);
      assert.deepEqual(await heads(), [['End', n - 1]]);
      await v.page.click('.pptx-mode-btn[data-mode="edit"]');
      await calm(v);
      await menu(0);
      await choose(v, 'Remove section, keep slides');
      await calm(v);
      assert.deepEqual([await heads(), (await order()).length], [[], n - 1]);
    }));

  test('a slide as a picture: looks like the slide on screen, with what was typed just now; also from the Preview', (h) =>
    edit(h, {}, async (v, host) => {
      const pictures = () => host.got.filter((m) => m.type === 'saveSlidePicture');
      const arrived = async (n) => {
        await until(() => pictures().length >= n);
        assert.equal(pictures().length, n, JSON.stringify(host.log));
        return pictures()[n - 1];
      };
      /** Mean difference (0-255) of the picture and the slide on the screen, both made small. */
      const difference = async (data) => {
        const clip = await v.eval(() => {
          const r = document.querySelector('.pptx-frame').getBoundingClientRect();
          return { x: r.x, y: r.y, width: r.width, height: r.height };
        });
        const screen = await v.page.screenshot({ clip, encoding: 'base64' });
        return v.eval(async (sources) => {
          const small = await Promise.all(sources.map(async (src) => {
            const img = new Image();
            img.src = 'data:image/png;base64,' + src;
            await img.decode();
            const canvas = new OffscreenCanvas(240, 135);
            const c = canvas.getContext('2d');
            c.imageSmoothingQuality = 'high';
            c.drawImage(img, 0, 0, 240, 135);
            return [c.getImageData(0, 0, 240, 135).data, img.naturalWidth];
          }));
          let sum = 0;
          for (let i = 0; i < small[0][0].length; i++) sum += Math.abs(small[0][0][i] - small[1][0][i]);
          return { mean: sum / (240 * 135 * 3), width: small[0][1] };
        }, [Buffer.from(data).toString('base64'), screen]);
      };
      await open(v, '2');
      await v.page.keyboard.type(' typed now');
      await tool(v, 'slide');
      await choose(v, 'Save as picture…');
      const first = await arrived(1);
      assert.equal(first.slide, 1);
      assert.match(host.ops().at(-1).text, /typed now/);
      await press(v, 'Escape');
      await calm(v);
      const seen = [];
      const count = await v.eval(() => document.querySelectorAll('.pptx-thumb').length);
      const check = async (data, i) => {
        if (process.env.FS_PICTURES) require('node:fs').writeFileSync(require('node:path').join(process.env.FS_PICTURES, `slide${i}.png`), data);
        const d = await difference(data);
        seen.push(d.mean);
        assert.ok(d.mean < 6, `slide ${i}: ${JSON.stringify(d)}`);
        assert.ok(d.width > 1500, JSON.stringify(d));
      };
      await check(first.data, 1);
      await v.page.click('.pptx-mode-btn[data-mode="preview"]');
      await calm(v);
      for (let i = 2; i <= Math.min(count, 8); i++) {
        await go(v, i);
        await v.page.focus('.pptx-thumbs');
        await press(v, 'Shift+F10');
        await choose(v, 'Save as picture…');
        const { slide, data } = await arrived(i);
        assert.equal(slide, i);
        await calm(v);
        await check(data, i);
      }
      assert.equal(await v.eval(() => document.querySelectorAll('.pptx-picture-room').length), 0);
      assert.equal(host.log.filter((m) => m.level === 'warn' || m.level === 'error').length, 0, JSON.stringify(host.log));
    }));

  test('text: letters typed before it is open stay at the clicked place when something else is clicked', (h) =>
    edit(h, {}, async (v, host) => {
      const before = (await shown(v, '2')).join('\n');
      await click(v, '2');
      const at = await v.eval(() => {
        const walk = document.createTreeWalker(document.querySelector('.pptx-frame [data-shape="2"]'), NodeFilter.SHOW_TEXT);
        const node = walk.nextNode();
        const range = document.createRange();
        range.setStart(node, 3);
        range.setEnd(node, 4);
        const r = range.getBoundingClientRect();
        return { x: r.left + 1, y: r.top + r.height / 2 };
      });
      host.slow = 300;
      await v.page.mouse.click(at.x, at.y);
      await atOnce(v, ['X', 'Y']);
      const r = await v.eval(() => {
        const box = document.querySelector('.pptx-stage').getBoundingClientRect();
        return { x: box.left + 3, y: box.top + 3 };
      });
      await v.page.mouse.click(r.x, r.y);
      host.slow = 0;
      await calm(v);
      await calm(v);
      assert.deepEqual(await selected(v), []);
      assert.equal(await (await saved(host)).text(S(1), '2'), before.slice(0, 3) + 'XY' + before.slice(3));
      // Escape and then more letters: they go on at the end of the text.
      await click(v, '2');
      await atOnce(v, ['1', 'Escape', '2', '3']);
      await calm(v);
      await calm(v);
      await press(v, 'Escape');
      assert.equal(await (await saved(host)).text(S(1), '2'), before.slice(0, 3) + 'XY' + before.slice(3) + '123');
    }));

  test('text: a save while the text opens holds the letters, and the next letters go on behind them', (h) =>
    edit(h, {}, async (v, host) => {
      const before = (await shown(v, '2')).join('\n');
      await click(v, '2');
      const at = await v.eval(() => {
        const range = document.createRange();
        const node = document.createTreeWalker(document.querySelector('.pptx-frame [data-shape="2"]'), NodeFilter.SHOW_TEXT).nextNode();
        range.setStart(node, 3);
        range.setEnd(node, 4);
        const r = range.getBoundingClientRect();
        return { x: r.left + 1, y: r.top + r.height / 2 };
      });
      host.slow = 300;
      await v.page.mouse.click(at.x, at.y);
      await atOnce(v, ['X', 'Enter', 'Y']);
      // What VS Code's save does: it asks the page only when the page said that something is typed.
      await v.eval(() => window.__fsDeliver([{ type: 'flushRequest', id: 99 }]));
      await v.frames(2);
      const sent = await v.eval(() => window.__posted.map((m) => (m.type === 'edit' ? m.intent.op.text : m.type)).filter((x) => ['draftTyped', 'X\nY', 'flushed'].includes(x)));
      assert.deepEqual(sent.slice(-3), ['draftTyped', 'X\nY', 'flushed']);
      await atOnce(v, ['Z']);
      host.slow = 0;
      await calm(v);
      await calm(v);
      await v.page.keyboard.type('!');
      await calm(v);
      assert.equal(await (await saved(host)).text(S(1), '2'), before.slice(0, 3) + 'X\nYZ!' + before.slice(3));
    }));

  test('text: a character of two units is kept as the first key, in the queue, and goes with one Backspace', (h) =>
    edit(h, {}, async (v, host) => {
      const before = (await shown(v, '2')).join('\n');
      await click(v, '2');
      await atOnce(v, ['\u{1F600}', 'a', '\u{1E900}', '\u{1F601}', 'Backspace', 'b']);
      await calm(v);
      await press(v, 'Escape');
      await calm(v);
      assert.equal(await (await saved(host)).text(S(1), '2'), before + '\u{1F600}a\u{1E900}b');
    }));

  test('text: Delete, Ctrl+A, Ctrl+Z and Ctrl+V before it is open count, in their order', (h) =>
    edit(h, {}, async (v, host) => {
      const before = (await shown(v, '2')).join('\n');
      const at = async (n) => {
        await click(v, '2');
        const r = await v.eval((n) => {
          const range = document.createRange();
          const node = document.createTreeWalker(document.querySelector('.pptx-frame [data-shape="2"]'), NodeFilter.SHOW_TEXT).nextNode();
          range.setStart(node, n);
          range.setEnd(node, n + 1);
          const r = range.getBoundingClientRect();
          return { x: r.left + 1, y: r.top + r.height / 2 };
        }, n);
        host.slow = 300;
        await v.page.mouse.click(r.x, r.y);
      };
      const text = async () => {
        host.slow = 0;
        await calm(v);
        await calm(v);
        if (await v.eval(() => !!document.activeElement.closest('.pptx-stage .pptx-editor'))) await press(v, 'Escape');
        await calm(v);
        return (await saved(host)).text(S(1), '2');
      };
      const back = async () => {
        while (host.done.length) await host.undo();
        await calm(v);
        await press(v, 'Escape');
        assert.deepEqual(await selected(v), []);
      };
      // The text opens in the end.
      await at(3);
      await atOnce(v, ['X', 'Delete', 'Y', 'Delete']);
      assert.equal(await text(), before.slice(0, 3) + 'XY' + before.slice(5));
      await back();
      // A click beside it before that: written without the editor.
      await at(3);
      await atOnce(v, ['Delete', 'X', 'Delete', 'Y']);
      await v.eval(() => window.__fsDeliver([{ type: 'flushRequest', id: 99 }]));
      await v.frames(2);
      await v.page.mouse.click(300, 200);
      assert.equal(await text(), before.slice(0, 3) + 'XY' + before.slice(5));
      await back();
      await at(3);
      await atOnce(v, ['a', 'Control+a', 'b', 'c']);
      assert.equal(await text(), 'bc');
      await back();
      // Ctrl+Z takes the letters back, a second one the step before them.
      await click(v, '2');
      await press(v, 'F2');
      await calm(v);
      await v.page.keyboard.type(' one');
      await calm(v);
      await press(v, 'Escape');
      host.slow = 300;
      await press(v, 'F2');
      await atOnce(v, ['a', 'b', 'Control+z']);
      assert.equal(await text(), `${before} one`);
      host.slow = 300;
      await press(v, 'F2');
      await atOnce(v, ['a', 'Control+z', 'Control+z', 'c']);
      assert.equal(await text(), `${before}c`);
      await back();
      // VS Code pastes a moment after the key, and sends it to the page.
      await at(3);
      assert.deepEqual(await atOnce(v, ['X', 'Control+v']), ['stopped', 'on']);
      await paste(v, { 'text/plain': 'P\u007f\r\nQ\tR' });
      await atOnce(v, ['Y']);
      assert.equal(await text(), before.slice(0, 3) + 'XP\nQ\tRY' + before.slice(3));
      assert.equal(host.ops().some((op) => op.kind === 'shapeInsert' || op.kind === 'shapeDelete'), false);
    }));

  test('the clipboard keys are for what has the focus, not for the text that is still selected in the notes', (h) =>
    edit(h, { slide: 4, refusals: true }, async (v, host) => {
      /** As VS Code does it: the event goes to the selected text. */
      const fromNotes = (type) => v.eval((type) => {
        window.__clip ??= new DataTransfer();
        document.querySelector('.pptx-notes .pptx-editor p').dispatchEvent(new ClipboardEvent(type, { clipboardData: window.__clip, bubbles: true, cancelable: true }));
      }, type);
      const notes = () => v.eval(() => document.querySelector('.pptx-notes .pptx-editor').innerText.trim());
      await v.page.click('.pptx-notes-body');
      await v.page.keyboard.type('Some notes');
      await press(v, 'Control+a');
      await calm(v);
      const old = await notes();
      const count = async () => (await (await saved(host)).shapes(S(4))).length;
      const shapes = await count();
      await click(v, '20');
      await fromNotes('cut');
      await calm(v);
      assert.deepEqual([await notes(), await count()], [old, shapes - 1]);
      await fromNotes('paste');
      await calm(v);
      assert.deepEqual([await notes(), await count(), (await selected(v)).length], [old, shapes, 1]);
      // Nothing is selected: nothing is cut.
      await press(v, 'Escape');
      await fromNotes('cut');
      await calm(v);
      assert.deepEqual([await notes(), await count()], [old, shapes]);
      // The notes themselves still cut.
      await v.page.click('.pptx-notes-body');
      await press(v, 'Control+a');
      await fromNotes('cut');
      await calm(v);
      assert.deepEqual([await notes(), await count()], ['', shapes]);
    }));

  test('cut: the object stays when Windows does not take the copy, and the message says so', (h) =>
    edit(h, { slide: 4 }, async (v, host) => {
      await v.eval(() => {
        const real = document.execCommand.bind(document);
        document.execCommand = (id, ...more) => {
          if (id !== 'paste') return real(id, ...more);
          document.body.dispatchEvent(new ClipboardEvent('paste', { clipboardData: window.__refused ? new DataTransfer() : window.__clip, bubbles: true, cancelable: true }));
          return true;
        };
        window.__refused = true;
      });
      await click(v, '20');
      await copyKey(v, 'cut');
      await calm(v);
      assert.equal(host.ops().length, 0);
      assert.match(await flash(v), /used by another program just now, so nothing was cut/);
      await v.eval(() => (window.__refused = false));
      await copyKey(v, 'cut');
      await calm(v);
      assert.deepEqual(host.ops().map((op) => op.kind), ['shapeDelete']);
    }));

  test('in the strip the keys are for the slides, also with a selected object; Ctrl+A takes all', (h) =>
    edit(h, {}, async (v, host) => {
      await click(v, '2');
      await v.page.click('.pptx-thumb[data-index="0"]');
      await copyKey(v, 'cut');
      await calm(v);
      assert.match(await flash(v), /Ctrl\+D duplicates them/);
      await press(v, 'Control+d');
      await calm(v);
      assert.deepEqual(host.ops().map((op) => op.kind), ['slideDuplicate']);
      await v.page.focus('.pptx-thumbs');
      await press(v, 'Control+a');
      const n = host.doc.engine.model().slides.length;
      const marked = await v.eval(() => [...document.querySelectorAll('.pptx-thumb')].map((x) => x.getAttribute('aria-selected')));
      assert.ok(marked.length > 2 && marked.every((x) => x === 'true'), marked.join());
      await press(v, 'Shift+F10');
      assert.ok((await menu(v)).includes(`Duplicate ${n} slides`), (await menu(v)).join());
      await press(v, 'Escape');
    }));

  test('a dialog keeps the keys: nothing moves, changes or is cut behind it', (h) =>
    edit(h, {}, async (v, host) => {
      await click(v, '2');
      await tool(v, 'arrange');
      await choose(v, 'Alternative text…');
      const title = await v.eval(() => { const r = document.querySelector('.pptx-dialog .fv-dialog-title').getBoundingClientRect(); return { x: r.x + 5, y: r.y + 5 }; });
      await v.page.mouse.click(title.x, title.y);
      for (const key of ['Delete', 'ArrowRight', 'PageDown', 'Control+d', 'Control+m', 'F5']) await press(v, key);
      await copyKey(v, 'cut');
      await calm(v);
      assert.deepEqual([host.ops(), await v.eval(() => [document.querySelector('.pptx-page-input').value, !!document.querySelector('.pptx-show'), !!document.querySelector('.pptx-dialog')])], [[], ['1', false, true]]);
      await press(v, 'Escape');
      assert.equal(await v.eval(() => !!document.querySelector('.pptx-dialog')), false);
    }));

  test('sections: one without slides is renamed with the keyboard', (h) =>
    edit(h, {}, async (v, host) => {
      const names = () => host.doc.engine.model().sections.map((x) => x.name);
      const section = async () => {
        await v.page.focus('.pptx-thumbs');
        await press(v, 'Shift+F10');
        await choose(v, 'Section…');
      };
      await press(v, 'End');
      await v.settle();
      const n = host.doc.engine.model().slides.length;
      await go(v, n);
      await section();
      await choose(v, 'Add section here…');
      await v.page.keyboard.type('Empty');
      await press(v, 'Enter');
      await calm(v);
      await v.page.focus('.pptx-thumbs');
      await press(v, 'Alt+ArrowUp');
      await calm(v);
      await section();
      assert.ok((await v.eval(() => document.querySelector('.pptx-menu').innerText)).includes('Sections without slides'));
      await press(v, 'End');
      await press(v, 'Enter');
      await press(v, 'Enter');
      await v.page.keyboard.type('Later');
      await press(v, 'Enter');
      await calm(v);
      assert.deepEqual(names(), ['Default Section', 'Later']);
    }));

  test('sections: a very long name stays in the strip and in the menu', (h) =>
    edit(h, {}, async (v, host) => {
      await v.page.focus('.pptx-thumbs');
      await press(v, 'Shift+F10');
      await choose(v, 'Section…');
      await choose(v, 'Add section here…');
      await v.eval(() => document.execCommand('insertText', false, 'W'.repeat(300)));
      await press(v, 'Enter');
      await calm(v);
      assert.equal(await v.eval(() => document.querySelector('.pptx-section-name').textContent), 'W'.repeat(255));
      await v.page.focus('.pptx-thumbs');
      await press(v, 'Shift+F10');
      await choose(v, 'Section…');
      const wide = await v.eval(() => [document.querySelector('.pptx-menu').getBoundingClientRect().right, innerWidth, document.querySelector('.pptx-menu').scrollWidth - document.querySelector('.pptx-menu').clientWidth, document.querySelector('.pptx-menu').offsetWidth]);
      assert.ok(wide[0] <= wide[1] && wide[2] <= 0 && wide[3] < 500, JSON.stringify(wide));
      assert.equal(host.ops().length, 1);
    }));

  test('look: a shape of "More shapes", its transparency, dashes and shadow; arrow heads only for lines', (h) =>
    edit(h, { slide: 3 }, async (v, host) => {
      const items = () => v.eval(() => [...document.querySelectorAll('.pptx-menu .fv-menu-label')].map((x) => x.textContent));
      await tool(v, 'shapes');
      await choose(v, 'More shapes…');
      assert.ok((await items()).length >= 24);
      assert.equal(await v.eval(() => [...document.querySelectorAll('.pptx-menu .fv-menu-icon path')].every((p) => p.getTotalLength() > 5)), true, 'every shape has its icon');
      await choose(v, 'Star');
      const r = await v.eval(() => (({ x, y }) => ({ x, y }))(document.querySelector('.pptx-frame').getBoundingClientRect()));
      await v.page.mouse.move(r.x + 40, r.y + 40);
      await v.page.mouse.down();
      await v.page.mouse.move(r.x + 160, r.y + 140, { steps: 4 });
      await v.page.mouse.up();
      await calm(v);
      const [star] = await selected(v);
      await tool(v, 'fill');
      await choose(v, 'Transparency…');
      await choose(v, '50 %');
      await calm(v);
      await tool(v, 'line');
      assert.ok(!(await items()).includes('Arrow heads…'));
      await choose(v, 'Dashes…');
      await choose(v, 'Long dashes');
      await calm(v);
      await tool(v, 'arrange');
      await choose(v, 'Shadow…');
      await choose(v, 'Below on the right');
      await calm(v);
      const look = await v.eval((id) => {
        const box = document.querySelector(`.pptx-frame [data-shape="${id}"]`);
        const path = box.querySelector('path');
        return [box.style.filter.startsWith('drop-shadow'), path.getAttribute('fill').slice(-2), !!path.getAttribute('stroke-dasharray')];
      }, star);
      assert.deepEqual(look, [true, '80', true]);
      await tool(v, 'fill');
      await choose(v, 'Transparency…');
      assert.equal(await v.eval(() => document.querySelector('.pptx-menu [aria-checked="true"]').textContent), '50 %');
      await press(v, 'Escape');
      await tool(v, 'shapes');
      await choose(v, 'Line');
      await v.page.mouse.click(r.x + 300, r.y + 200);
      await calm(v);
      await tool(v, 'line');
      await choose(v, 'Arrow heads…');
      await v.eval(() => [...document.querySelectorAll('.pptx-menu .fv-menu-item')].findLast((x) => x.textContent === 'Open arrow').click());
      await calm(v);
      assert.equal(host.ops().at(-1).tailEnd, 'arrow');
    }));

  test('slides from another file: pictures, choice, look; they come after the slide on screen', (h) =>
    edit(h, { slide: 2 }, async (v, host) => {
      const { vscode, writeTmp } = require('../host/load-host');
      const zip = await JSZip.loadAsync(H.sample('sample.pptx'));
      zip.file('ppt/theme/theme1.xml', (await zip.file('ppt/theme/theme1.xml').async('string')).replace(/<a:accent1>[\s\S]*?<\/a:accent1>/, '<a:accent1><a:srgbClr val="00AA11"/></a:accent1>'));
      const uri = writeTmp('wv-pptx-source/Other deck.pptx', await zip.generateAsync({ type: 'nodebuffer' }));
      const old = vscode.window.showOpenDialog;
      vscode.window.showOpenDialog = async () => [uri];
      try {
        await tool(v, 'slide');
        await choose(v, 'Slides from another file…');
        await v.page.waitForSelector('.pptx-pick .pptx-slide');
        await calm(v);
        assert.equal(await v.eval(() => document.querySelectorAll('.pptx-pick-item').length), 8);
        await press(v, 'Enter');
        assert.match(await v.eval(() => document.querySelector('.pptx-dialog [role="status"]').textContent), /Choose at least one/);
        const boxes = await v.page.$$('.pptx-pick-item');
        await boxes[2].click();
        await boxes[0].click();
        assert.match(await v.eval(() => document.querySelector('.pptx-dialog [role="status"]').textContent), /^2 of 8 chosen. They go after slide 2/);
        const inside = await v.eval(() => (({ left, top, right, bottom }) => left >= 0 && top >= 0 && right <= innerWidth && bottom <= innerHeight)(document.querySelector('.pptx-dialog').getBoundingClientRect()));
        assert.equal(inside, true);
        await v.page.select('.pptx-dialog [aria-label="Look"]', 'there');
        await v.page.click('.pptx-dialog [type="submit"]');
        await calm(v);
        assert.equal(await v.eval(() => document.querySelector('.pptx-page-input').value), '3');
        await host.save();
        assert.equal((await saved(host)).slides.length, 10);
        await tool(v, 'slide');
        await choose(v, 'New slide with layout…');
        const names = await v.eval(() => [...document.querySelectorAll('.pptx-menu .fv-menu-label')].map((x) => x.textContent));
        assert.equal(names.length, 2 * new Set(names).size, 'the new layouts are there too');
        await press(v, 'Escape');
        // A file that is no presentation.
        vscode.window.showOpenDialog = async () => [writeTmp('wv-pptx-source/bad.pptx', Buffer.from('hello'))];
        await tool(v, 'slide');
        await choose(v, 'Slides from another file…');
        await calm(v);
        assert.match(await v.eval(() => document.querySelector('.pptx-flash, [role="alert"]:not([hidden])').textContent), /No slides from bad.pptx/);
      } finally {
        vscode.window.showOpenDialog = old;
      }
    }));

  test('edit a chart: title, type, numbers, pasted cells, wrong numbers; undo; a locked chart says why', async (h) => {
    const { chartDeck, chartBook } = require('../pptx-chart-fixture');
    const title = () => document.querySelector('.pptx-dialog [aria-label="Name of series 1"]')?.value;
    const error = (v) => v.eval(() => document.querySelector('.pptx-dialog-error').textContent);
    const cell = async (v, label, text) => {
      await v.page.click(`.pptx-chart-grid [aria-label="${label}"]`);
      await press(v, 'Control+A');
      await v.page.keyboard.type(text);
    };
    await edit(h, { slide: 6, bytes: Buffer.from(await chartDeck({ table: true })) }, async (v, host) => {
      const at = await v.eval(() => (({ left, top, width, height }) => [left + width / 2, top + height / 2])(document.querySelector('.pptx-stage .pptx-chart').getBoundingClientRect()));
      await v.page.mouse.click(...at);
      await v.frames(2);
      await press(v, 'Enter');
      await v.page.waitForSelector('.pptx-chart-grid');
      assert.equal(await v.eval(title), '2023');
      await cell(v, '2023, Q1', '1,234');
      await press(v, 'Enter');
      assert.equal(await v.eval(() => document.activeElement.getAttribute('aria-label')), '2023, Q2', 'Enter goes down');
      await v.page.click('.pptx-dialog [type="submit"]');
      assert.match(await error(v), /two ways/);
      assert.equal(await v.eval(() => document.activeElement.getAttribute('aria-invalid')), 'true');
      await cell(v, '2023, Q1', '1.234,5');
      await v.page.click('.pptx-chart-grid [aria-label="2024, Q4"]');
      await paste(v, { 'text/plain': '7\t8\r\n9\t10\r\n' });
      await v.page.click('.pptx-dialog [type="submit"]');
      assert.match(await error(v), /needs a name/, 'the pasted column has no name yet');
      await v.page.keyboard.type('2025');
      await cell(v, 'Category 5', 'Q5');
      await v.page.type('.pptx-dialog input', ' now');
      await v.page.select('.pptx-dialog select', 'line');
      const inside = await v.eval(() => (({ left, top, right, bottom }) => left >= 0 && top >= 0 && right <= innerWidth && bottom <= innerHeight)(document.querySelector('.pptx-dialog').getBoundingClientRect()));
      assert.equal(inside, true);
      await v.page.click('.pptx-dialog [type="submit"]');
      await calm(v);
      assert.deepEqual(host.ops().at(-1).data, {
        categories: ['Q1', 'Q2', 'Q3', 'Q4', 'Q5'],
        series: [{ name: '2023', values: [1234.5, 135, 128, 150, null] }, { name: '2024', values: [132, 148, 141, 7, 9] }, { name: '2025', values: [null, null, null, 8, 10] }],
      });
      const file = await saved(host);
      assert.match(await file.xml('ppt/charts/chart1.xml'), /<c:lineChart>/);
      assert.deepEqual((await chartBook(await host.file())).cells.at(-1), ['Q5', null, 9, 10]);
      await press(v, 'Control+z');
      await calm(v);
      await press(v, 'Enter');
      await v.page.waitForSelector('.pptx-chart-grid');
      assert.deepEqual(await v.eval(() => [document.querySelector('.pptx-dialog select').value, document.querySelectorAll('.pptx-chart-grid tr').length]), ['column', 5]);
      await press(v, 'Escape');
    });
    await edit(h, { slide: 6 }, async (v) => {
      const at = await v.eval(() => (({ left, top, width, height }) => [left + width / 2, top + height / 2])(document.querySelector('.pptx-stage .pptx-chart').getBoundingClientRect()));
      await v.page.mouse.click(...at);
      await v.frames(2);
      await tool(v, 'arrange');
      await choose(v, 'Edit chart…');
      await v.page.waitForSelector('.pptx-dialog');
      assert.match(await v.eval(() => document.querySelector('.pptx-dialog').textContent), /no workbook inside the presentation/);
      assert.equal(await v.eval(() => document.querySelector('.pptx-chart-grid')), null);
      await press(v, 'Escape');
    });
  });

  test('links: on selected words with Ctrl+K, change, new words at the caret, on an object, remove', (h) =>
    edit(h, {}, async (v, host) => {
      const field = (label) => v.eval((label) => document.querySelector(`.pptx-dialog [aria-label="${label}"]`)?.value, label);
      const links = () => v.eval(() => [...document.querySelectorAll('.pptx-frame > .pptx-slide a')].map((a) => [a.textContent, a.getAttribute('href')]));
      await open(v, '2');
      await press(v, 'Control+A');
      await press(v, 'Control+K');
      await calm(v);
      const words = await field('Text');
      assert.ok(words.length > 3);
      await v.page.keyboard.type('nonsense');
      await press(v, 'Enter');
      assert.match(await v.eval(() => document.querySelector('.pptx-dialog-error').textContent), /Type an address/);
      await press(v, 'Control+A');
      await v.page.keyboard.type('example.com/x');
      await press(v, 'Enter');
      await calm(v);
      await press(v, 'Escape');
      await calm(v);
      assert.deepEqual(await links(), [[words, 'https://example.com/x']]);
      // The caret in the link: the whole link; now to a slide.
      await open(v, '2');
      await press(v, 'Control+K');
      await calm(v);
      assert.equal(await field('Web or e-mail address'), 'https://example.com/x');
      await v.page.select('.pptx-dialog [aria-label="Goes to"]', 'slide');
      await v.page.select('.pptx-dialog [aria-label="Slide"]', S(4));
      await v.page.focus('.pptx-dialog [aria-label="Slide"]');
      await v.page.click('.pptx-dialog [type="submit"]');
      await calm(v);
      assert.deepEqual(host.ops().at(-1).link, { slide: S(4) });
      await press(v, 'End');
      await v.page.keyboard.type(' and ');
      await press(v, 'Control+K');
      await calm(v);
      await v.page.keyboard.type('me@example.com');
      await press(v, 'Enter');
      await calm(v);
      await press(v, 'Escape');
      await calm(v);
      assert.deepEqual((await links()).at(-1), ['me@example.com', 'mailto:me@example.com']);
      const shape = (await v.eval(() => [...document.querySelectorAll('.pptx-frame [data-shape]')].map((x) => x.dataset.shape))).find((id) => id !== '2');
      await click(v, shape);
      await press(v, 'Control+K');
      await calm(v);
      await v.page.keyboard.type('https://example.com/o');
      await press(v, 'Enter');
      await calm(v);
      assert.deepEqual(host.ops().at(-1), { kind: 'link', slide: S(1), shape, link: { url: 'https://example.com/o' } });
      await tool(v, 'arrange');
      await choose(v, 'Remove link');
      await calm(v);
      assert.equal(host.ops().at(-1).link, null);
      await host.save();
      assert.match(await (await saved(host)).xml(S(1)), /hlinksldjump/);
    }));
});

H.suite('pptx: slide show (S7)', ({ test }) => {
  const count = (v) => v.eval(() => document.querySelector('.pptx-show-count')?.textContent ?? null);
  const present = (host) => host.got.filter((m) => m.type === 'present').map((m) => m.on);
  const preview = async (h, opts, fn) => {
    const host = await pptxEditHost('deck.pptx', opts.bytes ?? H.sample('sample.pptx'), opts);
    try {
      await h.use(host, { width: 1200, height: 800, before: host.before, ...opts }, (v) => fn(v, host));
    } finally {
      host.dispose();
    }
  };

  test('F5 fills the page; keys go through the slides, hidden ones are left out; the screen behind the last slide; Escape', (h) =>
    preview(h, {}, async (v, host) => {
      const hidden = await v.eval(() => [...document.querySelectorAll('.pptx-thumb-hidden')].map((x) => Number(x.dataset.index) + 1));
      assert.equal(hidden.length, 1);
      await press(v, 'F5');
      await v.settle();
      assert.equal(await count(v), '1 / 8');
      const [show, slide] = await v.eval(() => ['.pptx-show', '.pptx-show-frame > .pptx-slide'].map((x) => (({ x, y, width, height }) => ({ x, y, width, height }))(document.querySelector(x).getBoundingClientRect())));
      assert.deepEqual(show, { x: 0, y: 0, width: 1200, height: 800 });
      assert.ok(Math.abs(slide.width - 1200) < 2 && Math.abs(slide.height - 675) < 2, JSON.stringify(slide));
      assert.deepEqual(present(host), [true]);
      const seen = [1];
      for (const key of ['ArrowRight', 'Space', 'PageDown', 'n', 'Enter', 'ArrowDown']) {
        await press(v, key);
        await v.settle();
        seen.push(parseInt(await count(v), 10));
      }
      assert.deepEqual(seen, [1, 2, 3, 4, 5, 6, 7, 8].filter((n) => n !== hidden[0]));
      await press(v, 'ArrowRight');
      assert.match(await v.eval(() => document.querySelector('.pptx-show-text').textContent), /^End of the slide show/);
      await press(v, 'ArrowLeft');
      assert.equal(await count(v), '8 / 8');
      await press(v, 'Home');
      assert.equal(await count(v), '1 / 8');
      await v.page.keyboard.type('5');
      await press(v, 'Enter');
      await v.settle();
      assert.equal(await count(v), '5 / 8');
      assert.equal(await v.eval(() => document.querySelectorAll('.pptx-show-frame .pptx-table td').length > 0), true);
      await press(v, 'Escape');
      await v.settle();
      assert.equal(await count(v), null);
      assert.deepEqual(present(host), [true, false]);
      assert.equal(await v.eval(() => document.querySelector('.pptx-page-input').value), '5', 'the slide of the show is the one on screen');
    }));

  test('Zen Mode that was on before the show stays on: then the show did not make the page higher', (h) =>
    preview(h, {}, async (v, host) => {
      const last = () => host.got.filter((m) => m.type === 'present').at(-1);
      const show = async (wait, height) => {
        await press(v, 'F5');
        await v.settle();
        if (height) await v.page.setViewport({ width: 1200, height });
        await v.after(wait);
        await press(v, 'Escape');
        await v.settle();
        return last();
      };
      assert.deepEqual(await show(2100), { type: 'present', on: false, keep: true });
      assert.deepEqual(await show(0), { type: 'present', on: false }, 'too early to know');
      assert.deepEqual(await show(2100, 850), { type: 'present', on: false });
      // Full screen off and on again: VS Code needs the same moment as at the start.
      await press(v, 'F5');
      await v.settle();
      await v.after(2100);
      await press(v, 'f');
      await press(v, 'f');
      await press(v, 'Escape');
      await v.settle();
      assert.deepEqual(last(), { type: 'present', on: false }, 'too early after the second time');
    }));

  test('click, link to a slide, black and white screen, laser pointer; the bar goes away and comes back', (h) =>
    preview(h, {}, async (v, host) => {
      await v.page.click('.pptx-show-btn');
      await v.settle();
      await v.page.mouse.click(300, 300);
      await v.settle();
      assert.equal(await count(v), '2 / 8');
      await press(v, 'b');
      assert.equal(await v.eval(() => document.querySelector('.pptx-show-frame').hidden && document.querySelector('.pptx-show-black').getAttribute('aria-pressed')), 'true');
      await press(v, 'w');
      assert.equal(await v.eval(() => getComputedStyle(document.querySelector('.pptx-show-text')).backgroundColor), 'rgb(255, 255, 255)');
      await press(v, 'ArrowRight');
      assert.equal(await count(v), '2 / 8', 'the first key brings the slide back');
      await press(v, 'l');
      await v.page.mouse.move(420, 310);
      const dot = await v.eval(() => (({ x, y, width }) => [x + width / 2, y + width / 2])(document.querySelector('.pptx-laser').getBoundingClientRect()));
      assert.deepEqual(dot.map(Math.round), [420, 310]);
      await v.after(2700);
      assert.equal(await v.eval(() => getComputedStyle(document.querySelector('.pptx-show-bar')).opacity), '0');
      await v.page.mouse.move(430, 320);
      await v.after(300);
      assert.equal(await v.eval(() => getComputedStyle(document.querySelector('.pptx-show-bar')).opacity), '1');
      await press(v, 'f');
      assert.deepEqual(present(host), [true, false]);
      // Links to slides stay in the show.
      const at = await v.eval(() => {
        for (const x of document.querySelectorAll('.pptx-thumb')) if (/link/i.test(x.title)) return Number(x.dataset.index) + 1;
        return 0;
      });
      if (at) {
        await v.page.keyboard.type(String(at));
        await press(v, 'Enter');
        await v.settle();
      }
      await v.page.click('.pptx-show-end');
      assert.equal(await count(v), null);
      assert.deepEqual(present(host), [true, false], 'the window was given back already');
    }));

  test('F5 again does not reach VS Code (it starts debugging); Enter follows a link that has the focus', (h) =>
    edit(h, {}, async (v, host) => {
      await host.other({ kind: 'link', slide: S(1), shape: '2', from: [0, 0], to: [0, 4], link: { slide: S(5) } });
      await calm(v);
      await v.eval(() => {
        window.leaked = [];
        window.addEventListener('keydown', (e) => window.leaked.push(e.key));
      });
      await press(v, 'F5');
      await v.settle();
      await press(v, 'ArrowRight');
      await v.settle();
      await press(v, 'Shift+F5');
      assert.equal(await count(v), '2 / 8');
      await press(v, 'F5');
      await v.settle();
      assert.equal(await count(v), '1 / 8', 'from the start again');
      assert.deepEqual((await v.eval(() => window.leaked)).filter((k) => k === 'F5'), []);
      await v.eval(() => document.querySelector('.pptx-show-frame a[href]').focus());
      await press(v, 'Enter');
      await v.settle();
      assert.equal(await count(v), '5 / 8');
      await press(v, 'Escape');
    }));

  test('an edit in a second panel of the file: the show goes on, in the same window', (h) =>
    preview(h, {}, async (v, host) => {
      await press(v, 'F5');
      await v.page.keyboard.type('3');
      await press(v, 'Enter');
      await press(v, 's');
      await v.settle();
      const other = T.createPanel();
      host.provider.resolveCustomEditor(host.doc, other, token);
      const ask = (msg, type) => (other.send(msg), waitFor(() => other.posted.find((m) => m.type === type), 15000, type));
      await ask({ type: 'ready' }, 'init');
      await ask({ type: 'startEdit' }, 'editModel');
      const change = (editId, op) => other.send({ type: 'edit', editId, baseVersion: host.doc.version, intent: { kind: 'pptxEdit', op } });
      const { shapes } = await host.doc.engine.read({ kind: 'slide', slide: S(3) });
      const inits = () => host.panel.posted.filter((m) => m.type === 'init').length;
      const before = inits();
      change(1, { kind: 'text', slide: S(3), shape: shapes[0].id, from: [0, 0], to: [0, 0], text: 'NEW ' });
      await until(() => inits() > before);
      await calm(v);
      assert.equal(await count(v), '3 / 8');
      assert.match(await v.eval(() => document.querySelector('.pptx-show-frame').textContent), /NEW /);
      assert.equal(await v.eval(() => document.querySelector('.pptx-show-side').hidden), false, 'the speaker view stays');
      await press(v, 'ArrowRight');
      assert.equal(await count(v), '4 / 8', 'the keys go to the show');
      await press(v, 'Escape');
      await v.settle();
      assert.deepEqual(present(host), [true, false]);
      other.dispose();
    }));

  test('speaker view: next slide, notes, time; typed text is shown at once in a show from Edit; the show does not edit', (h) =>
    edit(h, {}, async (v, host) => {
      await open(v, '2');
      await v.page.keyboard.type(' NOW');
      await press(v, 'Shift+F5');
      await calm(v);
      assert.match(await v.eval(() => document.querySelector('.pptx-show-frame').textContent), /Presentation NOW/);
      await press(v, 's');
      await v.settle();
      const side = await v.eval(() => [document.querySelector('.pptx-show-notes').textContent, document.querySelector('.pptx-show-time').textContent, !!document.querySelector('.pptx-show-next .pptx-slide')]);
      assert.ok(side[0].length > 10 && side[0] !== 'No speaker notes.', side[0]);
      assert.match(side[1], /^00:0\d$/);
      assert.equal(side[2], true);
      const steps = host.done.length;
      await press(v, 'Delete');
      await v.page.keyboard.type('x');
      await paste(v, { 'text/plain': 'pasted' });
      await calm(v);
      assert.equal(host.done.length, steps);
      await press(v, 'Escape');
      await v.settle();
      assert.equal(await v.eval(() => !!document.querySelector('.pptx-editing') && !document.querySelector('.pptx-show')), true);
    }));

  test('narrow panel: the bar and the speaker view fit; Tab stays inside the show', (h) =>
    preview(h, { width: 380, height: 500 }, async (v) => {
      await v.page.focus('.pptx-app');
      await press(v, 'F5');
      await press(v, 's');
      await v.settle();
      const wide = await v.eval(() => [...document.querySelectorAll('.pptx-show-bar, .pptx-show-side, .pptx-show-stage')].map((x) => x.getBoundingClientRect()).every((r) => r.left >= 0 && r.right <= innerWidth + 0.5 && r.height > 20));
      assert.equal(wide, true);
      for (let i = 0; i < 12; i++) {
        await press(v, 'Tab');
        assert.equal(await v.eval(() => !!document.activeElement.closest('.pptx-show')), true);
      }
    }));
});

H.suite('pptx editor: text (P1, P2, P3)', ({ test }) => {
  test('type into a title: shown at once, sent as one small edit, saved, undone and done again', (h) =>
    edit(h, {}, async (v, host) => {
      await open(v, '2');
      await v.page.keyboard.type(' 2026');
      assert.deepEqual(await shown(v, '2'), ['FileStudio Sample Presentation 2026']);
      await calm(v);
      assert.deepEqual(host.ops(), [{ kind: 'text', slide: S(1), shape: '2', from: [0, 30], to: [0, 30], text: ' 2026' }]);
      assert.equal(host.done.length, 1);
      assert.equal(await v.eval(() => document.querySelector('.pptx-thumb .pptx-slide [class*="pptx-text-body"]').textContent.includes('2026')), true, 'the thumbnail follows');
      let file = await saved(host);
      assert.equal(await file.text(S(1), '2'), 'FileStudio Sample Presentation 2026');
      await press(v, 'Control+z');
      await calm(v);
      assert.deepEqual(await shown(v, '2'), ['FileStudio Sample Presentation']);
      await press(v, 'Control+y');
      await calm(v);
      assert.deepEqual(await shown(v, '2'), ['FileStudio Sample Presentation 2026']);
      await press(v, 'Escape');
      await v.settle();
      assert.equal(await v.eval(() => !!document.querySelector('.pptx-frame .pptx-editor')), false);
      assert.deepEqual(await selected(v), ['2'], 'the shape stays selected');
      await v.reload();
      file = await saved(host);
      assert.equal(await file.text(S(1), '2'), 'FileStudio Sample Presentation 2026');
    }));

  test('typing on a selected shape, Enter, Shift+Enter, Backspace over paragraphs, the caret stays where it is', (h) =>
    edit(h, { slide: 2 }, async (v, host) => {
      await click(v, '2');
      await v.page.focus('.pptx-stage');
      await v.page.keyboard.type('!!');
      await calm(v);
      assert.deepEqual(await shown(v, '2'), ['Bullets and text formatting!!']);
      await press(v, 'Enter');
      await v.page.keyboard.type('second');
      await press(v, 'Shift+Enter');
      await v.page.keyboard.type('line');
      await calm(v);
      await v.page.keyboard.type('s'); // the slide was drawn again: the caret did not move
      await calm(v);
      const file = await saved(host);
      assert.equal(await file.text(S(2), '2'), 'Bullets and text formatting!!\nsecond\vlines');
      for (let i = 0; i < 14; i++) await press(v, 'Backspace');
      await calm(v);
      assert.equal(await (await saved(host)).text(S(2), '2'), 'Bullets and text formatting!');
    }));

  test('formats of the selection: bold, size, colour, font, highlight, clear; the bar shows them', (h) =>
    edit(h, {}, async (v, host) => {
      await open(v, '2');
      await press(v, 'Home');
      for (let i = 0; i < 10; i++) await press(v, 'Shift+ArrowRight');
      await press(v, 'Control+b');
      await tool(v, 'size');
      await choose(v, '60');
      await tool(v, 'color');
      await choose(v, 'Red');
      await calm(v);
      assert.equal(await v.eval(() => document.querySelector('.pptx-tool-bold').getAttribute('aria-pressed')), 'true');
      assert.equal(await v.eval(() => document.querySelector('.pptx-tool-size').innerText.trim()), '60');
      let [p] = await (await saved(host)).paragraphs(S(1), '2');
      assert.deepEqual(p.runs.map((r) => [r.text, r.bold, r.size]), [['FileStudio', true, 60], [' Sample Presentation', false, 48]]);
      assert.notEqual(p.runs[0].color, p.runs[1].color);
      await tool(v, 'clear');
      await calm(v);
      [p] = await (await saved(host)).paragraphs(S(1), '2');
      assert.deepEqual([...new Set(p.runs.map((r) => `${r.bold} ${r.size} ${r.color}`))].length, 1, JSON.stringify(p.runs));
      // Without a selection: for the next typed text only.
      await press(v, 'End');
      await press(v, 'Control+i');
      await v.page.keyboard.type('new');
      await calm(v);
      [p] = await (await saved(host)).paragraphs(S(1), '2');
      assert.deepEqual(p.runs.map((r) => [r.text, r.italic]).at(-1), ['new', true]);
    }));

  test('format of whole objects; alignment, bullets, level, line spacing', (h) =>
    edit(h, { slide: 2 }, async (v, host) => {
      await click(v, '2');
      await press(v, 'Control+u');
      await press(v, 'Control+e');
      await calm(v);
      let file = await saved(host);
      let list = await file.paragraphs(S(2), '2');
      assert.equal(list[0].align, 'center');
      assert.ok(list[0].runs.every((r) => r.underline));
      await open(v, '3');
      await press(v, 'Control+Home');
      await press(v, 'Tab');
      await v.settle();
      assert.equal((await host.ops()).at(-1)?.style?.level, 1, 'Tab at the start of a paragraph = one level more');
      await tool(v, 'bullets');
      await choose(v, 'None');
      await tool(v, 'spacing');
      await choose(v, '1.5');
      await calm(v);
      file = await saved(host);
      list = await file.paragraphs(S(2), '3');
      assert.equal(list[0].level, 1);
      assert.equal(list[0].bullet, 'none');
      assert.match(await file.xml(S(2)), /<a:lnSpc><a:spcPct val="150000"\/><\/a:lnSpc>/);
    }));

  test('paste and copy are text; an input method (IME) is sent when it is done; a table cell', (h) =>
    edit(h, { slide: 5 }, async (v, host) => {
      await open(v, '10', '2,0');
      await press(v, 'Control+a');
      await paste(v, { 'text/plain': 'One\r\nTwo\u0000' });
      await calm(v);
      assert.equal(await (await saved(host)).text(S(5), '10', [2, 0]), 'One\nTwo');
      await press(v, 'Tab');
      await v.settle();
      await v.page.waitForFunction(() => document.querySelector('.pptx-frame [data-cell="2,1"] .pptx-editor'));
      await press(v, 'Control+a');
      const cdp = await v.page.createCDPSession();
      await cdp.send('Input.imeSetComposition', { text: 'か', selectionStart: 1, selectionEnd: 1 });
      await v.after(700);
      const before = host.ops().length;
      await cdp.send('Input.imeSetComposition', { text: 'かな', selectionStart: 2, selectionEnd: 2 });
      await cdp.send('Input.insertText', { text: '仮名' });
      await calm(v);
      assert.equal(host.ops().length, before + 1);
      assert.equal(await (await saved(host)).text(S(5), '10', [2, 1]), '仮名');
    }));

  test('speaker notes: typed, a slide without notes gets them, saved', (h) =>
    edit(h, { slide: 3 }, async (v, host) => {
      await v.page.click('.pptx-notes-body');
      await v.page.keyboard.type('Say hello');
      await press(v, 'Enter');
      await v.page.keyboard.type('and wait');
      await calm(v);
      assert.equal(await (await saved(host)).notes(S(3)), 'Say hello\nand wait');
      await press(v, 'Control+z');
      await calm(v);
      assert.equal(host.undone.length, 1);
      await go(v, 1);
      assert.match(await v.eval(() => document.querySelector('.pptx-notes-body').innerText), /^Speaker notes for the title slide/);
    }));
});

/** Drags from one point to another in steps. */
const drag = async (v, from, to, keys = []) => {
  const m = v.page.mouse;
  await m.move(from.x, from.y);
  await m.down();
  await m.move((from.x + to.x) / 2, (from.y + to.y) / 2, { steps: 3 });
  await m.move(to.x, to.y, { steps: 3 });
  for (const k of keys) await v.page.keyboard.down(k);
  if (keys.length) await m.move(to.x + 1, to.y);
  await m.up();
  for (const k of keys) await v.page.keyboard.up(k);
  await v.settle();
};
/** Pixels on the screen for one point of the slide. */
const px = (v) => v.eval(() => document.querySelector('.pptx-frame').getBoundingClientRect().width / 960);
const near = (a, b, by = 1.2) => assert.ok(Math.abs(a - b) <= by, `${a} is about ${b}`);
const thumbs = (v) => v.eval(() => [...document.querySelectorAll('.pptx-thumb')].map((x) => x.querySelector('.pptx-slide')?.innerText.trim().split('\n')[0] ?? ''));

H.suite('pptx editor: objects (P5, P6, P7, P9)', ({ test }) => {
  test('move with the mouse at 68 % and at 150 %; a title gets its own place only now; the arrow keys are one step', (h) =>
    edit(h, {}, async (v, host) => {
      const k = await px(v);
      const a = await place(v, '3');
      await drag(v, { x: a.cx, y: a.cy }, { x: a.cx + 60 * k, y: a.cy + 45 * k }, ['Alt']);
      await calm(v);
      let info = await (await saved(host)).shape(S(1), '3');
      near(info.x, 181, 2);
      near(info.y, 341, 2);
      near(info.w, 720, 0.01);
      assert.match(await (await saved(host)).xml(S(1)), /<p:ph type="subTitle"[^>]*\/><\/p:nvPr><\/p:nvSpPr><p:spPr><a:xfrm>/);
      const steps = host.done.length;
      for (let i = 0; i < 4; i++) await press(v, 'ArrowLeft');
      await press(v, 'Control+ArrowUp');
      await calm(v);
      assert.equal(host.done.length, steps + 1);
      const now = await (await saved(host)).shape(S(1), '3');
      near(now.x, info.x - 20, 0.01);
      near(now.y, info.y - 1, 0.01);
      await press(v, 'Control+z');
      await press(v, 'Control+z');
      await calm(v);
      info = await (await saved(host)).shape(S(1), '3');
      near(info.x, 120, 0.01);
      // Another zoom: the same way on the screen is less on the slide.
      while ((await v.eval(() => parseInt(document.querySelector('.pptx-zoom-label, [class*="zoom"] [aria-live], .pptx-zoom').textContent, 10))) < 150) await press(v, 'Control+=');
      await v.settle();
      const k2 = await px(v);
      assert.ok(k2 > 1.9, String(k2));
      const b = await place(v, '3');
      await drag(v, { x: 700, y: b.cy }, { x: 700 + 50 * k2, y: b.cy }, ['Alt']);
      await calm(v);
      info = await (await saved(host)).shape(S(1), '3');
      near(info.x, 170, 2);
    }));

  test('resize, turn, snap to the middle of the slide, several objects, Escape while dragging', (h) =>
    edit(h, { slide: 3 }, async (v, host) => {
      const k = await px(v);
      await click(v, '10');
      const handle = (sel) => v.eval((sel) => { const r = document.querySelector(`.pptx-sel ${sel}`).getBoundingClientRect(); return { x: r.x + r.width / 2, y: r.y + r.height / 2 }; }, sel);
      let at = await handle('[data-hx="1"][data-hy="1"]');
      await drag(v, at, { x: at.x + 30 * k, y: at.y + 8 * k }, ['Alt']);
      await calm(v);
      let info = await (await saved(host)).shape(S(3), '10');
      near(info.w, 150, 2.5);
      near(info.h, 98, 1.5);
      near(info.x, 60, 0.01);
      at = await handle('.pptx-rotate');
      const c = await place(v, '10');
      await drag(v, at, { x: c.cx + 100, y: c.cy }, []);
      await calm(v);
      info = await (await saved(host)).shape(S(3), '10');
      near(info.rot, 90, 0.01);
      // The middle of the slide is 480 pt: the ellipse (middle at 408) stops there.
      const e = await place(v, '12');
      await v.page.mouse.move(e.cx, e.cy);
      await v.page.mouse.down();
      await v.page.mouse.move(e.cx + 40 * k, e.cy + 60 * k, { steps: 4 });
      await v.page.mouse.move(e.cx + 72 * k + 3, e.cy + 60 * k, { steps: 4 });
      assert.equal(await v.eval(() => document.querySelectorAll('.pptx-guide-x').length), 1, 'a snap line');
      await v.page.mouse.up();
      await calm(v);
      info = await (await saved(host)).shape(S(3), '12');
      near(info.x + info.w / 2, 480, 0.1);
      // Two objects, then Escape while they are dragged.
      const n = host.done.length;
      await click(v, '14');
      const h15 = await place(v, '15');
      await v.page.keyboard.down('Shift');
      await v.page.mouse.click(h15.cx, h15.cy);
      await v.page.keyboard.up('Shift');
      assert.deepEqual(await selected(v), ['14', '15']);
      await v.page.mouse.move(h15.cx, h15.cy);
      await v.page.mouse.down();
      await v.page.mouse.move(h15.cx + 50, h15.cy + 50, { steps: 4 });
      await press(v, 'Escape');
      await v.page.mouse.up();
      await calm(v);
      assert.equal(host.done.length, n);
      near((await place(v, '15')).cx, h15.cx, 0.6);
      await press(v, 'Delete');
      await calm(v);
      const file = await saved(host);
      assert.equal(await file.shape(S(3), '14'), undefined);
      assert.equal(await file.shape(S(3), '15'), undefined);
      assert.equal(host.done.length, n + 1);
    }));

  test('a line keeps its ends; a group moves as one, a child is only for text; the order; duplicate', (h) =>
    edit(h, { slide: 4 }, async (v, host) => {
      await click(v, '12');
      assert.deepEqual(await selected(v), ['10'], 'the first click takes the group');
      await click(v, '12');
      assert.deepEqual(await selected(v), ['12'], 'the second click the object inside');
      await open(v, '12');
      await v.page.keyboard.type('Z');
      await calm(v);
      await press(v, 'Escape');
      await press(v, 'Escape');
      assert.deepEqual(await selected(v), ['10']);
      await press(v, 'ArrowRight');
      await calm(v);
      let file = await saved(host);
      assert.equal(await file.text(S(4), '12'), 'AZ');
      near((await file.shape(S(4), '10')).x, 65, 0.01);
      await click(v, '21');
      await press(v, 'Control+Shift+[');
      await calm(v);
      file = await saved(host);
      assert.equal((await file.shapes(S(4)))[0].id, '21');
      await press(v, 'Control+d');
      await calm(v);
      file = await saved(host);
      const copy = (await file.shapes(S(4))).filter((x) => x.kind === 'picture');
      assert.equal(copy.length, 3);
      assert.deepEqual(await selected(v), [copy.find((x) => !['20', '21'].includes(x.id)).id], 'the copy is selected');
    }));

  test('insert a text box, a shape and a line by drawing, a shape with the keyboard; fill, line, width', (h) =>
    edit(h, { slide: 3 }, async (v, host) => {
      const k = await px(v);
      const f = await v.eval(() => { const r = document.querySelector('.pptx-frame').getBoundingClientRect(); return { x: r.x, y: r.y }; });
      const at = (x, y) => ({ x: f.x + x * k, y: f.y + y * k });
      await tool(v, 'textBox');
      await drag(v, at(500, 40), at(800, 90));
      await v.page.waitForSelector('.pptx-frame .pptx-editor');
      await v.page.keyboard.type('New box');
      await calm(v);
      let file = await saved(host);
      const box = (await file.shapes(S(3))).at(-1);
      assert.equal(await file.text(S(3), box.id), 'New box');
      near(box.x, 500, 1.5);
      near(box.w, 300, 2);
      await press(v, 'Escape');
      await tool(v, 'shapes');
      await choose(v, 'Rectangle');
      await drag(v, at(700, 440), at(820, 500));
      await tool(v, 'fill');
      await choose(v, 'Green');
      await tool(v, 'line');
      await choose(v, '3 pt');
      await calm(v);
      file = await saved(host);
      const rect = (await file.shapes(S(3))).at(-1);
      assert.equal(rect.lineWidth, 3);
      assert.match(rect.fill, /^[0-9A-F]{6}$/);
      await tool(v, 'shapes');
      await choose(v, 'Arrow');
      await drag(v, at(900, 100), at(800, 60));
      await calm(v);
      const line = (await (await saved(host)).shapes(S(3))).at(-1);
      assert.equal(line.kind, 'line');
      assert.ok(line.flipH && line.flipV, JSON.stringify(line));
      await v.page.focus('.pptx-tool-shapes');
      await press(v, 'Enter');
      await press(v, 'Escape');
      await press(v, 'Escape');
      await calm(v);
    }));

  test('pictures: pasted, replaced from a file, alternative text', (h) =>
    edit(h, { slide: 4 }, async (v, host) => {
      const png = await (await JSZip.loadAsync(H.sample('sample.pptx'))).file('ppt/media/image1.png').async('base64');
      await v.eval((png) => {
        const dt = new DataTransfer();
        dt.items.add(new File([Uint8Array.from(atob(png), (c) => c.charCodeAt(0))], 'a.png', { type: 'image/png' }));
        document.querySelector('.pptx-stage').dispatchEvent(new ClipboardEvent('paste', { clipboardData: dt, bubbles: true, cancelable: true }));
      }, png);
      await calm(v);
      let pics = (await (await saved(host)).shapes(S(4))).filter((x) => x.kind === 'picture');
      assert.equal(pics.length, 3);
      await click(v, '20');
      await tool(v, 'arrange');
      await choose(v, 'Alternative text');
      await v.page.waitForSelector('.pptx-dialog textarea');
      await press(v, 'Control+a');
      await v.page.keyboard.type('A colour field');
      await v.page.click('.pptx-dialog button[type="submit"]');
      await calm(v);
      const chooser = v.page.waitForFileChooser();
      await tool(v, 'arrange');
      await choose(v, 'Replace picture');
      const file = require('node:path').join(require('node:os').tmpdir(), `fs-pic-${process.pid}.png`);
      require('node:fs').writeFileSync(file, Buffer.from(png, 'base64'));
      await (await chooser).accept([file]);
      await calm(v);
      require('node:fs').rmSync(file);
      const out = await saved(host);
      assert.equal((await out.shape(S(4), '20')).alt, 'A colour field');
      assert.equal(host.ops().at(-1).kind, 'pictureReplace');
      pics = (await out.shapes(S(4))).filter((x) => x.kind === 'picture');
      assert.equal(pics.length, 3);
    }));
});

H.suite('pptx editor: slides, tables, find (P4, P8, P10)', ({ test }) => {
  test('slides: new, duplicate, hide, move with keys and by dragging, delete, undo', (h) =>
    edit(h, {}, async (v, host) => {
      await press(v, 'Control+m');
      await calm(v);
      assert.equal(await v.eval(() => document.querySelector('.pptx-page-total').textContent), 'of 9');
      assert.equal(await v.eval(() => document.querySelector('.pptx-page-input').value), '2', 'the new slide is shown');
      assert.match(await v.eval(() => document.querySelector('.pptx-frame').innerText), /Click to add/);
      await v.eval(() => document.querySelector('.pptx-thumbs').focus());
      await press(v, 'Alt+ArrowUp');
      await calm(v);
      let slides = (await saved(host)).slides.map((s) => s.title);
      assert.equal(slides[1], 'FileStudio Sample Presentation');
      await press(v, 'Delete');
      await calm(v);
      slides = (await saved(host)).slides;
      assert.equal(slides.length, 8);
      await v.eval(() => document.querySelector('.pptx-thumbs').focus());
      await press(v, 'Control+d');
      await calm(v);
      slides = (await saved(host)).slides.map((s) => s.title);
      assert.deepEqual(slides.slice(0, 3), ['FileStudio Sample Presentation', 'FileStudio Sample Presentation', 'Bullets and text formatting']);
      await tool(v, 'slide');
      await choose(v, 'Hide');
      await calm(v);
      assert.equal((await saved(host)).slides[1].hidden, true);
      // Drag the first slide behind the third.
      const r = await v.eval(() => [...document.querySelectorAll('.pptx-thumb')].map((x) => { const b = x.getBoundingClientRect(); return { x: b.x + b.width / 2, y: b.y, b: b.bottom, i: x.dataset.index }; }).sort((a, b) => a.i - b.i));
      await drag(v, { x: r[0].x, y: r[0].y + 30 }, { x: r[0].x, y: r[2].b - 5 });
      await calm(v);
      const moved = (await saved(host)).slides;
      assert.deepEqual(moved.slice(0, 3).map((s) => [s.title, s.hidden]), [['FileStudio Sample Presentation', true], ['Bullets and text formatting', false], ['FileStudio Sample Presentation', false]]);
      while (host.done.length) await press(v, 'Control+z');
      await calm(v);
      assert.deepEqual((await saved(host)).slides.map((s) => s.id), [1, 2, 3, 4, 5, 6, 7, 8].map(S));
      assert.equal(await v.eval(() => document.querySelector('.pptx-page-total').textContent), 'of 8');
    }));

  test('a slide that is deleted while its notes are on the way: no error, the next slide has its notes', (h) =>
    edit(h, {}, async (v, host) => {
      const reads = () => host.got.filter((m) => m.type === 'engineRead' && m.query.kind === 'notes' && m.query.slide === S(2)).length;
      const gone = host.other({ kind: 'slideDelete', slides: [S(2)] }, () => until(reads)); // the question waits behind it
      await v.eval(() => {
        const box = document.querySelector('.pptx-page-input');
        box.value = '2';
        box.dispatchEvent(new KeyboardEvent('keydown', { key: 'Enter', bubbles: true, cancelable: true }));
      });
      await gone;
      await calm(v);
      assert.equal(reads(), 1);
      assert.equal(await v.eval(() => document.querySelector('.pptx-page-total').textContent), 'of 7');
      assert.equal(await v.eval(() => document.querySelector('.pptx-notes [contenteditable]')?.getAttribute('contenteditable')), 'true');
    }));

  test('several slides at once: Shift+click, delete; the last slide stays', (h) =>
    edit(h, { refusals: true }, async (v, host) => {
      const at = (i) => v.eval((i) => { const r = document.querySelector(`.pptx-thumb[data-index="${i}"]`).getBoundingClientRect(); return [r.x + r.width / 2, r.y + 40]; }, i);
      await v.page.keyboard.down('Shift');
      await v.page.mouse.click(...(await at(3)));
      await v.page.keyboard.up('Shift');
      await v.settle();
      assert.equal(await v.eval(() => document.querySelectorAll('.pptx-thumb-marked').length), 3, 'and the slide on screen');
      await v.eval(() => document.querySelector('.pptx-thumbs').focus());
      await press(v, 'Delete');
      await calm(v);
      assert.equal((await saved(host)).slides.length, 4);
      await v.eval(() => document.querySelector('.pptx-thumbs').focus());
      await press(v, 'Shift+ArrowDown');
      await press(v, 'Shift+ArrowDown');
      await press(v, 'Shift+ArrowDown');
      await press(v, 'Delete');
      await calm(v);
      assert.equal((await saved(host)).slides.length, 4);
      assert.equal(host.refused().length, 1);
      assert.equal(await v.eval(() => document.querySelector('.pptx-flash').hidden), false, 'the reason is shown');
    }));

  test('table: rows and columns from the menu, Tab in the last cell adds a row; slide background', (h) =>
    edit(h, { slide: 5 }, async (v, host) => {
      await click(v, '10', '3,1');
      await tool(v, 'table');
      await choose(v, 'Row below');
      await calm(v);
      let info = await (await saved(host)).shape(S(5), '10');
      assert.deepEqual([info.rows, info.columns], [8, 4]);
      await click(v, '10', '4,1');
      await tool(v, 'table');
      await choose(v, 'Delete row');
      await calm(v);
      await open(v, '10', '6,3');
      await press(v, 'Tab');
      await calm(v);
      info = await (await saved(host)).shape(S(5), '10');
      assert.deepEqual([info.rows, info.columns], [8, 4]);
      await tool(v, 'slide');
      await choose(v, 'Background colour');
      await choose(v, 'Yellow');
      await calm(v);
      assert.match(await (await saved(host)).xml(S(5)), /<p:bg><p:bgPr><a:solidFill><a:srgbClr val="[0-9A-F]{6}"/);
    }));

  test('find goes over slides and notes; replace one, replace all in one step', (h) =>
    edit(h, {}, async (v, host) => {
      await press(v, 'Control+f');
      await v.page.keyboard.type('slide');
      await v.after(300);
      await v.settle();
      const status = () => v.eval(() => document.querySelector('.pdf-find-status').textContent);
      const n = Number(/of (\d+)/.exec(await status())[1]);
      assert.ok(n > 3, await status());
      await press(v, 'Enter');
      await v.settle();
      assert.equal(await status(), `1 of ${n}`);
      assert.equal(await v.eval(() => CSS.highlights.get('pptx-find')?.size), 1);
      await v.page.click('[aria-label="Replace with"]');
      await v.page.keyboard.type('page');
      await v.eval(() => [...document.querySelectorAll('.pptx-find button')].find((b) => b.textContent === 'Replace').click());
      await calm(v);
      assert.equal(await status(), `1 of ${n - 1}`);
      const steps = host.done.length;
      await v.eval(() => [...document.querySelectorAll('.pptx-find button')].find((b) => b.textContent === 'Replace all').click());
      await calm(v);
      assert.equal(await status(), 'No results');
      assert.equal(host.done.length, steps + 1);
      const file = await saved(host);
      for (const s of file.slides) {
        assert.doesNotMatch(await file.notes(s.id), /slide/i);
        for (const x of await file.shapes(s.id)) if (x.text && x.kind !== 'table') assert.doesNotMatch(await file.text(s.id, x.id), /slide/i);
      }
      await press(v, 'Escape');
      assert.equal(await v.eval(() => !!document.querySelector('.pptx-find')), false);
    }));

  test('after Replace all the focus is in the find bar, Escape closes it, and the message does not cover it', (h) =>
    edit(h, {}, async (v) => {
      await press(v, 'Control+h');
      await v.page.keyboard.type('Presentation');
      await H.becomes(() => v.eval(() => /of [1-9]/.test(document.querySelector('.pdf-find-status').textContent)), true);
      const btn = await v.page.evaluateHandle(() => [...document.querySelectorAll('.pptx-find button')].find((b) => b.textContent === 'Replace all'));
      await btn.click();
      await H.becomes(() => v.eval(() => document.querySelector('.pdf-find-status').textContent), 'No results');
      const [flash, bar] = await v.eval(() => ['.pptx-flash', '.pptx-find'].map((s) => document.querySelector(s).getBoundingClientRect().toJSON()));
      assert.ok(flash.height > 0 && flash.top >= bar.bottom, `message ${flash.top}, bar ${bar.bottom}`);
      assert.equal(await v.eval(() => document.querySelector('.pptx-find').contains(document.activeElement)), true);
      await v.page.keyboard.press('Escape');
      assert.equal(await v.eval(() => !!document.querySelector('.pptx-find')), false);
    }));

  test('Ctrl+F in the Preview opens Edit with the find bar', (h) =>
    edit(h, {}, async (v) => {
      await v.page.click('.pptx-mode-btn[data-mode="preview"]');
      await v.page.waitForFunction(() => !document.querySelector('.pptx-editing'));
      await v.settle();
      await press(v, 'Control+f');
      await v.page.waitForSelector('.pptx-editing .pptx-find');
      assert.equal(await v.eval(() => document.activeElement?.getAttribute('aria-label')), 'Find in presentation');
    }));

  test('back to the Preview: the slides are the edited ones, the editor is gone; a refused edit shows the reason', (h) =>
    edit(h, {}, async (v) => {
      await open(v, '2');
      await v.page.keyboard.type(' X');
      await v.page.click('.pptx-mode-btn[data-mode="preview"]');
      await v.page.waitForFunction(() => window.__received.filter((m) => m.type === 'init').length === 2);
      await calm(v);
      assert.equal(await v.eval(() => !!document.querySelector('.pptx-editing, .pptx-frame .pptx-editor, .pptx-sel')), false);
      assert.match(await v.eval(() => document.querySelector('.pptx-frame').innerText), /Presentation X/);
      assert.equal(await v.eval(() => document.querySelector('.pptx-tools').hidden), true);
    }));
});

H.suite('pptx editor: small panels, slow host, other slides', ({ test }) => {
  test('a narrow panel: one row of tools, the others in More, their menus open there; no sideways scroll', (h) =>
    edit(h, { width: 420, slide: 2 }, async (v, host) => {
      const bar = await v.eval(() => { const b = document.querySelector('.pptx-tools'); return [b.scrollWidth <= b.clientWidth, b.clientHeight < 56, document.documentElement.scrollWidth <= innerWidth]; });
      assert.deepEqual(bar, [true, true, true]);
      await click(v, '2');
      await v.page.click('.pptx-tools > .fv-more');
      await v.eval(() => [...document.querySelectorAll('.fv-menu .fv-menu-item')].find((x) => x.textContent.startsWith('Font size')).click());
      await v.frames(2);
      const r = await v.eval(() => { const b = document.querySelector('.pptx-menu').getBoundingClientRect(); return [b.left >= 0, b.right <= innerWidth, b.bottom <= innerHeight]; });
      assert.deepEqual(r, [true, true, true]);
      await choose(v, '54');
      await calm(v);
      assert.equal((await (await saved(host)).paragraphs(S(2), '2'))[0].runs[0].size, 54);
    }));

  test('a slow host: fast typing, a format and another slide in between lose nothing', (h) =>
    edit(h, { slow: 120 }, async (v, host) => {
      await open(v, '2');
      await v.page.keyboard.type(' and more words than one');
      await press(v, 'Control+b');
      await v.page.keyboard.type(' bold');
      await go(v, 2);
      await open(v, '2');
      await v.page.keyboard.type('.');
      await go(v, 1);
      await calm(v);
      const file = await saved(host);
      const [p] = await file.paragraphs(S(1), '2');
      assert.deepEqual(p.runs.map((r) => [r.text, r.bold]), [['FileStudio Sample Presentation and more words than one', false], [' bold', true]]);
      assert.equal(await file.text(S(2), '2'), 'Bullets and text formatting.');
      assert.deepEqual(await shown(v, '2'), ['FileStudio Sample Presentation and more words than one bold']);
    }));

  test('an object that is inserted, or changes its fill, while a text is open is shown; the text stays open', (h) =>
    edit(h, { slide: 3 }, async (v, host) => {
      await open(v, '10');
      const color = () => v.eval(() => document.querySelector('.pptx-frame [data-shape="10"] svg path').getAttribute('fill'));
      const old = await color();
      await tool(v, 'fill');
      await choose(v, 'Green');
      await calm(v);
      assert.notEqual(await color(), old);
      await v.page.keyboard.type('!');
      await calm(v);
      assert.deepEqual(await shown(v, '10'), ['Rectangle!']);
      assert.equal(await v.eval(() => document.activeElement.matches('.pptx-frame .pptx-editor')), true);
      await v.eval(() => document.querySelector('.pptx-tool-textBox').click());
      await calm(v);
      const box = (await (await saved(host)).shapes(S(3))).at(-1).id;
      assert.equal(await v.eval((id) => document.activeElement.closest('[data-shape]')?.dataset.shape === id, box), true, 'the new text box is open');
    }));

  test('Home right after the text opens or is drawn again: the letter lands at the start', (h) =>
    edit(h, {}, async (v, host) => {
      await open(v, '2');
      await press(v, 'Home');
      await v.page.keyboard.type('A');
      await calm(v);
      assert.equal(await (await saved(host)).text(S(1), '2'), 'AFileStudio Sample Presentation');
    }));

  test('undo while a text is open puts the caret behind the change; undo of a deleted slide shows it', (h) =>
    edit(h, {}, async (v, host) => {
      await open(v, '2');
      await v.page.keyboard.type('123');
      await calm(v);
      await press(v, 'Home');
      await v.page.keyboard.type('A');
      await calm(v);
      await press(v, 'Control+z');
      await calm(v);
      await v.page.keyboard.type('B');
      await calm(v);
      assert.equal(await (await saved(host)).text(S(1), '2'), 'BFileStudio Sample Presentation123');
      await press(v, 'Escape');
      await v.eval(() => document.querySelector('.pptx-thumbs').focus());
      await press(v, 'Delete');
      await calm(v);
      assert.match(await v.eval(() => document.querySelector('.pptx-frame').innerText), /\n\nBullets/);
      await press(v, 'Control+z');
      await calm(v);
      assert.match(await v.eval(() => document.querySelector('.pptx-frame').innerText), /^BFileStudio/m);
    }));

  for (const slow of [0, 60, 300]) {
    test(`typing goes on at once after Undo (answers after ${slow} ms)`, (h) =>
      edit(h, { slow }, async (v, host) => {
        await open(v, '2');
        await press(v, 'Home');
        for (let i = 0; i < 11; i++) await press(v, 'Delete');
        await calm(v);
        await press(v, 'End');
        await press(v, 'Control+z');
        await v.page.keyboard.type('NEW');
        await calm(v);
        assert.equal(await (await saved(host)).text(S(1), '2'), 'FileStudio Sample PresentationNEW');
        assert.deepEqual(await shown(v, '2'), ['FileStudio Sample PresentationNEW']);
        await v.page.keyboard.type(' first');
        await press(v, 'Control+z');
        await v.page.keyboard.type(' one two three four five six seven', { delay: 40 });
        await calm(v);
        assert.equal(await (await saved(host)).text(S(1), '2'), 'FileStudio Sample PresentationNEW one two three four five six seven');
        assert.deepEqual(await shown(v, '2'), ['FileStudio Sample PresentationNEW one two three four five six seven']);
      }));

    test(`another panel edits the same text or the same notes while the user types (answers after ${slow} ms)`, (h) =>
      edit(h, { slow }, async (v, host) => {
        await open(v, '2');
        await v.page.keyboard.type(' typed');
        await host.other({ kind: 'text', slide: S(1), shape: '2', from: [0, 0], to: [0, 0], text: 'OTHER ' });
        await v.page.keyboard.type(' text here', { delay: 60 });
        await calm(v);
        await v.page.keyboard.type(' ok');
        await calm(v);
        const text = 'OTHER FileStudio Sample Presentation typed text here ok';
        assert.equal(await (await saved(host)).text(S(1), '2'), text);
        assert.deepEqual(await shown(v, '2'), [text]);
        await press(v, 'Escape');
        const notes = () => v.eval(() => [...document.querySelectorAll('.pptx-notes .pptx-editor p')].map((p) => p.textContent).join('\n'));
        const old = await notes();
        await v.eval(() => document.querySelector('.pptx-notes .pptx-editor').focus());
        await press(v, 'Control+End');
        await v.page.keyboard.type(' typed');
        await host.other({ kind: 'notes', slide: S(1), text: `OTHER PANEL ${old}` });
        await v.page.keyboard.type(' here', { delay: 60 });
        await calm(v);
        assert.equal(await (await saved(host)).notes(S(1)), `OTHER PANEL ${old} typed here`);
        assert.equal(await notes(), `OTHER PANEL ${old} typed here`);
      }));
  }
});

/** 'copy' or 'cut' where the focus is; `pasteCopied` pastes what it put in the clipboard. */
const copyKey = async (v, type) => {
  await v.eval((type) => {
    window.__clip = new DataTransfer();
    document.activeElement.dispatchEvent(new ClipboardEvent(type, { clipboardData: window.__clip, bubbles: true, cancelable: true }));
  }, type);
  await v.settle();
};
const pasteCopied = async (v) => {
  await v.eval(() => document.activeElement.dispatchEvent(new ClipboardEvent('paste', { clipboardData: window.__clip, bubbles: true, cancelable: true })));
  await calm(v);
};
const flash = (v) => v.eval(() => { const el = document.querySelector('.pptx-flash'); return el.hidden ? '' : el.innerText; });
const live = (v) => v.eval(() => [...document.querySelectorAll('[aria-live]')].map((x) => x.textContent).join(' | '));
const menu = (v) => v.eval(() => [...document.querySelectorAll('.pptx-menu [role^="menuitem"]')].map((x) => (x.getAttribute('aria-label') || x.textContent).trim()));
const middle = (v, sel) => v.eval((sel) => { const r = document.querySelector(sel).getBoundingClientRect(); return { x: r.x + r.width / 2, y: r.y + r.height / 2 }; }, sel);
const shiftClick = async (v, id, cell) => {
  const r = await place(v, id, cell);
  await v.page.keyboard.down('Shift');
  await v.page.mouse.click(r.cx, r.cy);
  await v.page.keyboard.up('Shift');
  await v.settle();
};

H.suite('pptx editor: copy to other slides, groups, cells, crop (S1 - S6)', ({ test }) => {
  test('copy, cut and paste on another slide: a picture and a group; one step each; saved', (h) =>
    edit(h, { slide: 4 }, async (v, host) => {
      await click(v, '20');
      await shiftClick(v, '12');
      await copyKey(v, 'copy');
      assert.match(await live(v), /2 objects copied/);
      await pasteCopied(v);
      let file = await saved(host);
      const twin = (await file.shapes(S(4))).filter((x) => x.kind === 'picture').at(-1);
      near(twin.x, 494, 0.01);
      await press(v, 'Control+z');
      await calm(v);
      await go(v, 2);
      await pasteCopied(v);
      await pasteCopied(v);
      file = await saved(host);
      const pics = (await file.shapes(S(2))).filter((x) => x.kind === 'picture');
      assert.deepEqual(pics.map((x) => [x.x, x.y]), [[480, 130], [494, 144]]);
      assert.equal((await file.shapes(S(2))).filter((x) => x.kind === 'group').length, 2);
      assert.equal((await selected(v)).length, 2, 'the pasted objects are selected');
      assert.deepEqual(await v.eval(() => [...document.querySelectorAll('.pptx-frame image')].map((x) => /^(data|blob):/.test(x.getAttribute('href') ?? x.getAttribute('xlink:href')))), [true, true], 'the pictures are shown');
      // Cut: gone here, at the same place there; undo gives it back.
      const steps = host.done.length;
      await copyKey(v, 'cut');
      await calm(v);
      assert.equal(host.done.length, steps + 1);
      assert.equal((await (await saved(host)).shapes(S(2))).filter((x) => x.kind === 'picture').length, 1);
      await go(v, 1);
      await pasteCopied(v);
      file = await saved(host);
      assert.deepEqual((await file.shapes(S(1))).filter((x) => x.kind === 'picture').map((x) => x.x), [494]);
      await press(v, 'Control+z');
      await press(v, 'Control+z');
      await calm(v);
      file = await saved(host);
      assert.equal((await file.shapes(S(1))).length, 2);
      assert.equal((await file.shapes(S(2))).filter((x) => x.kind === 'picture').length, 2);
    }));

  test('group and ungroup with the keys; an object in a group is moved, sized and reached with the keyboard', (h) =>
    edit(h, { slide: 3 }, async (v, host) => {
      const k = await px(v);
      await click(v, '10');
      await shiftClick(v, '33');
      await press(v, 'Control+g');
      await calm(v);
      const [group] = await selected(v);
      let file = await saved(host);
      assert.equal((await file.shape(S(3), group)).kind, 'group');
      const before = await place(v, '33');
      await press(v, 'Enter');
      assert.deepEqual(await selected(v), ['10'], 'Enter goes into the group');
      await press(v, 'Tab');
      assert.deepEqual(await selected(v), ['33']);
      assert.match(await live(v), /2 of 2 in the group/);
      await press(v, 'ArrowRight');
      await press(v, 'ArrowRight');
      await v.frames(2);
      near((await place(v, '33')).x, before.x + 10 * k, 1);
      await calm(v);
      near((await place(v, '33')).x, before.x + 10 * k, 1);
      file = await saved(host);
      near((await file.shape(S(3), '33')).x, 502, 0.01);
      near((await file.shape(S(3), group)).x, 60, 0.6);
      const at = await place(v, '10');
      await click(v, '10');
      await drag(v, { x: at.cx, y: at.cy }, { x: at.cx + 40 * k, y: at.cy + 20 * k }, ['Alt']);
      const quick = await place(v, '10');
      await calm(v);
      const drawn = await place(v, '10');
      near(quick.x, drawn.x, 1);
      near(quick.y, drawn.y, 1);
      near((await (await saved(host)).shape(S(3), '10')).x, 100, 1.5);
      const corner = await middle(v, '.pptx-sel [data-hx="1"][data-hy="1"]');
      await drag(v, corner, { x: corner.x + 24 * k, y: corner.y + 12 * k }, ['Alt']);
      await calm(v);
      near((await (await saved(host)).shape(S(3), '10')).w, 144, 2);
      await press(v, 'Escape');
      assert.deepEqual(await selected(v), [group]);
      await press(v, 'Control+Shift+g');
      await calm(v);
      assert.deepEqual((await selected(v)).sort(), ['10', '33']);
      file = await saved(host);
      assert.equal((await file.shapes(S(3))).some((x) => x.kind === 'group'), false);
      near((await file.shape(S(3), '33')).rot, 30, 0.01);
      const steps = host.done.length;
      await press(v, 'Control+z');
      await calm(v);
      assert.equal(host.undone.length, 1);
      assert.equal(host.done.length, steps - 1);
      assert.equal((await (await saved(host)).shape(S(3), '33')).parent, group);
    }));

  test('a small object is moved when it is taken in the middle, its handles do not cover it', (h) =>
    edit(h, { slide: 4, width: 640 }, async (v, host) => {
      const r = await place(v, '22'); // one line of text
      assert.ok(r.h < 30, `it is small: ${r.h}`);
      await v.page.mouse.click(r.cx, r.cy);
      await v.settle();
      const before = await (await saved(host)).shape(S(4), '22');
      await drag(v, { x: r.cx, y: r.cy }, { x: r.cx - 40, y: r.cy + 40 }, ['Alt']);
      await calm(v);
      const now = await (await saved(host)).shape(S(4), '22');
      near(now.h, before.h, 0.01);
      assert.ok(now.y > before.y + 20, `${before.y} -> ${now.y}`);
    }));

  test('typing in a text that reaches over the edge of the slide does not push the slide aside', (h) =>
    edit(h, {}, async (v, host) => {
      await host.other({ kind: 'geometry', slide: S(1), items: [{ shape: '2', x: 700 }] });
      await calm(v);
      // (The stage around it may scroll, it has scroll bars.)
      const edge = () => v.eval(() => {
        const slide = document.querySelector('.pptx-frame .pptx-slide');
        const frame = document.querySelector('.pptx-frame').getBoundingClientRect();
        return [slide, slide.firstElementChild].map((x) => Math.round(x.getBoundingClientRect().x - frame.x));
      });
      const before = await edge();
      await v.eval(() => document.querySelector('.pptx-stage').focus());
      await press(v, 'Tab');
      await open(v, '2');
      await v.page.keyboard.type(' and much more text behind it');
      await calm(v);
      await v.eval(() => document.querySelector('.pptx-frame [data-shape="2"]').scrollIntoView({ block: 'nearest', inline: 'nearest' }));
      assert.deepEqual(await edge(), before);
    }));

  test('lines attached to shapes: drawn from site to site, they follow; an end is dragged away and back; with the menu', (h) =>
    edit(h, { slide: 3 }, async (v, host) => {
      const k = await px(v);
      const line = async (id) => (await (await saved(host)).shape(S(3), id));
      const a = await place(v, '16');
      await tool(v, 'shapes');
      await choose(v, 'Arrow');
      await v.page.mouse.move(a.cx, a.cy + 3);
      await v.frames(1);
      assert.ok(await v.eval(() => document.querySelectorAll('.pptx-site').length) === 0, 'an arrow shape has no sites here');
      await press(v, 'Escape');
      const [r, e] = [await place(v, '10'), await place(v, '12')]; // a rectangle and an ellipse
      await tool(v, 'shapes');
      await choose(v, 'Arrow');
      await v.page.mouse.move(r.cx, r.cy);
      await v.frames(1);
      assert.equal(await v.eval(() => document.querySelectorAll('.pptx-site').length), 4);
      await drag(v, { x: r.x + r.w - 2, y: r.cy + 2 }, { x: e.x + 3, y: e.cy + 3 });
      await calm(v);
      const [id] = await selected(v);
      let now = await line(id);
      assert.deepEqual([now.start, now.end], ['10', '12']);
      near(now.x, 180, 0.1);
      near(now.w, 168, 0.1);
      near(now.h, 0, 0.1);
      // The ellipse moves: the line goes with it, in the same step.
      const steps = host.done.length;
      await click(v, '12');
      for (let i = 0; i < 4; i++) await press(v, 'ArrowDown');
      await calm(v);
      assert.equal(host.done.length, steps + 1);
      now = await line(id);
      near(now.h, 20, 0.1);
      // Away with the end, then to the top of the ellipse.
      const grip = async () => {
        const at = await middle(v, `.pptx-sel[data-id="${id}"] [data-end="end"]`);
        return at;
      };
      const pickLine = async () => {
        await v.page.focus('.pptx-stage');
        await press(v, 'Escape');
        for (let i = 0; i < 40 && (await selected(v))[0] !== id; i++) await press(v, 'Tab');
      };
      await pickLine();
      assert.match(await live(v), /attached to Rectangle 10 and Ellipse 12/);
      await drag(v, await grip(), { x: e.x - 30 * k, y: e.y + 130 * k }, ['Alt']);
      await calm(v);
      now = await line(id);
      assert.deepEqual([now.start, now.end], ['10', undefined]);
      const top = await place(v, '12');
      await drag(v, await grip(), { x: top.cx + 2, y: top.y + 1 });
      await calm(v);
      now = await line(id);
      assert.deepEqual([now.start, now.end], ['10', '12']);
      near(now.x + now.w, 408, 0.2);
      await press(v, 'Control+z');
      await press(v, 'Control+z');
      await calm(v);
      assert.equal((await line(id)).end, '12');
      // Two objects and the menu; an elbow that is turned has its handles at its ends.
      await click(v, '12');
      await shiftClick(v, '10');
      await tool(v, 'arrange');
      await choose(v, 'Connect with an arrow');
      await calm(v);
      const [second] = await selected(v);
      now = await line(second);
      assert.deepEqual([now.start, now.end], ['12', '10']);
      await tool(v, 'shapes');
      await choose(v, 'More shapes');
      await choose(v, 'Elbow connector');
      const [s1, s2] = [await place(v, '12'), await place(v, '19')];
      await drag(v, { x: s1.cx, y: s1.y + s1.h - 1 }, { x: s2.cx, y: s2.y + 1 }); // bottom to the top of a parallelogram: no sites there
      await calm(v);
      now = await line((await selected(v))[0]);
      assert.deepEqual([now.start, now.end], ['12', undefined]);
      const [h1, h2] = [await middle(v, '.pptx-sel [data-end="start"]'), await middle(v, '.pptx-sel [data-end="end"]')];
      near(h1.x, s1.cx, 2);
      near(h1.y, s1.y + s1.h, 2);
      near(h2.x, s2.cx, 2);
      near(h2.y, s2.y + 1, 2);
    }));

  test('same size as the first selected object', (h) =>
    edit(h, { slide: 4 }, async (v, host) => {
      await click(v, '20');
      await shiftClick(v, '23');
      await tool(v, 'arrange');
      await choose(v, 'Same width and height');
      await calm(v);
      const info = await (await saved(host)).shape(S(4), '23');
      assert.deepEqual([info.w, info.h, info.x], [240, 160, 480]);
      assert.equal(host.done.length, 1);
    }));

  test('table cells: select with the mouse and the keys, merge keeps all text, colour, vertical place, split', (h) =>
    edit(h, { slide: 5 }, async (v, host) => {
      const first = await saved(host);
      const [a, b] = [await first.text(S(5), '10', [2, 0]), await first.text(S(5), '10', [2, 1])];
      await click(v, '10', '2,0');
      await shiftClick(v, '10', '2,1');
      assert.equal(await v.eval(() => document.querySelectorAll('.pptx-sel-cells').length), 1);
      const [c1, c2, mark] = [await place(v, '10', '2,0'), await place(v, '10', '2,1'), await v.eval(() => document.querySelector('.pptx-sel-cells').getBoundingClientRect().width)];
      near(mark, c1.w + c2.w, 3);
      await tool(v, 'fill');
      await choose(v, 'Green');
      await tool(v, 'align');
      await choose(v, 'Bottom');
      await calm(v);
      await tool(v, 'table');
      await choose(v, 'Merge cells');
      await calm(v);
      let file = await saved(host);
      const merged = await file.text(S(5), '10', [2, 0]);
      assert.ok(merged.includes(a) && merged.includes(b), merged);
      assert.equal((await file.xml(S(5))).split('gridSpan="2"').length, 3);
      assert.equal(await v.eval(() => document.querySelector('.pptx-frame [data-cell="2,0"]').colSpan), 2);
      assert.equal(host.done.length, 3);
      await tool(v, 'align');
      assert.equal(await v.eval(() => [...document.querySelectorAll('.pptx-menu [aria-checked="true"]')].some((x) => x.textContent.includes('Bottom'))), true);
      await press(v, 'Escape');
      await click(v, '10', '2,0');
      await tool(v, 'table');
      await choose(v, 'Split the merged cell');
      await calm(v);
      file = await saved(host);
      assert.equal((await file.xml(S(5))).split('gridSpan="2"').length, 2);
      assert.equal(await file.text(S(5), '10', [2, 0]), merged, 'no text is lost');
      // The keyboard
      await click(v, '10', '3,1');
      await v.page.focus('.pptx-stage');
      await press(v, 'Alt+Shift+ArrowDown');
      await press(v, 'Alt+Shift+ArrowRight');
      assert.match(await live(v), /2 rows and 2 columns of cells/);
      await tool(v, 'fill');
      await choose(v, 'No fill');
      await calm(v);
      assert.deepEqual(host.ops().at(-1), { kind: 'cellStyle', slide: S(5), shape: '10', range: [3, 1, 4, 2], fill: 'none' });
      await click(v, '10', '5,2');
      await tool(v, 'table');
      assert.ok((await menu(v)).some((x) => x.startsWith('Merge with the cell below')));
      await choose(v, 'Split into two columns');
      await calm(v);
      assert.equal((await (await saved(host)).shape(S(5), '10')).columns, 5);
      await press(v, 'Control+z');
      await calm(v);
      assert.equal((await (await saved(host)).shape(S(5), '10')).columns, 4);
    }));

  test('colour of a cell while its text is open: the typed text stays, typing goes on; Shift+F10 and a narrow panel', (h) =>
    edit(h, { slide: 5, width: 420 }, async (v, host) => {
      const fromMore = async (label, item) => {
        await v.page.click('.pptx-tools > .fv-more');
        await v.eval((label) => [...document.querySelectorAll('.fv-menu .fv-menu-item')].find((x) => x.textContent.startsWith(label)).click(), label);
        await v.frames(2);
        const r = await v.eval(() => { const b = document.querySelector('.pptx-menu').getBoundingClientRect(); return [b.left >= 0, b.right <= innerWidth, b.bottom <= innerHeight]; });
        assert.deepEqual(r, [true, true, true]);
        await choose(v, item);
      };
      await open(v, '10', '3,1');
      await v.page.keyboard.type('AB');
      await fromMore('Fill', 'Yellow');
      await calm(v);
      await v.page.keyboard.type('CD');
      await calm(v);
      const file = await saved(host);
      assert.match(await file.text(S(5), '10', [3, 1]), /ABCD/);
      assert.equal(host.ops().find((x) => x.kind === 'cellStyle').range.join(), '3,1,3,1');
      await press(v, 'Escape');
      await press(v, 'Shift+F10');
      await v.frames(2);
      assert.ok((await menu(v)).some((x) => x.startsWith('Split into two rows')), String(await menu(v)));
      await choose(v, 'Split into two rows');
      await calm(v);
      assert.equal((await (await saved(host)).shape(S(5), '10')).rows, 8);
    }));

  test('text at the top, middle, bottom of an object; superscript and subscript', (h) =>
    edit(h, { slide: 3 }, async (v, host) => {
      await click(v, '10');
      await tool(v, 'align');
      await choose(v, 'Top');
      await calm(v);
      assert.match(await (await saved(host)).xml(S(3)), /anchor="t"/);
      await open(v, '10');
      await v.page.keyboard.type('m2');
      await press(v, 'Shift+ArrowLeft');
      await press(v, 'Control+.');
      await calm(v);
      const script = async () => (await (await saved(host)).paragraphs(S(3), '10')).at(-1).runs.at(-1);
      let run = await script();
      assert.deepEqual([run.text, run.script], ['2', 1]);
      await press(v, 'Control+,');
      await calm(v);
      run = await script();
      assert.deepEqual([run.text, run.script], ['2', -1]);
      await tool(v, 'size');
      assert.equal(await v.eval(() => [...document.querySelectorAll('.pptx-menu [aria-checked="true"]')].some((x) => x.textContent.includes('Subscript'))), true);
      await choose(v, 'Subscript');
      await calm(v);
      assert.ok(!(await script()).script);
    }));

  test('crop: with the mouse, with the keyboard, Escape, the whole picture again; a turned picture', (h) =>
    edit(h, { slide: 4 }, async (v, host) => {
      const k = await px(v);
      const crop = async (id) => (await (await saved(host)).shape(S(4), id)).crop;
      const start = async (id) => {
        await click(v, id);
        await tool(v, 'arrange');
        await choose(v, 'Crop');
        await v.page.waitForSelector('.pptx-crop-frame');
      };
      await start('20');
      const at = await middle(v, '.pptx-crop-frame [data-hx="-1"][data-hy="0"]');
      await drag(v, at, { x: at.x + 60 * k, y: at.y });
      near((await v.eval(() => document.querySelector('.pptx-crop-frame').getBoundingClientRect().width)) / k, 180, 1.5);
      await press(v, 'Enter');
      await calm(v);
      near((await crop('20')).l, 0.25, 0.01);
      let info = await (await saved(host)).shape(S(4), '20');
      near(info.x, 540, 2);
      near(info.w, 180, 2);
      assert.equal(host.done.length, 1);
      // Keys: Escape sends nothing, Enter does.
      await start('20');
      await press(v, 'Tab');
      await press(v, 'ArrowDown');
      assert.match(await live(v), /Top side, 3 percent cut off/);
      await press(v, 'Escape');
      await calm(v);
      assert.equal(host.done.length, 1);
      assert.deepEqual(await selected(v), ['20']);
      await start('20');
      for (const key of ['Tab', 'Tab', 'ArrowLeft', 'ArrowLeft', 'Control+ArrowLeft', 'Enter']) await press(v, key);
      await calm(v);
      near((await crop('20')).r, 11 / 240, 0.001);
      await tool(v, 'arrange');
      await choose(v, 'Show the whole picture');
      await calm(v);
      info = await (await saved(host)).shape(S(4), '20');
      assert.deepEqual(info.crop, { l: 0, t: 0, r: 0, b: 0 });
      near(info.x, 480, 0.1);
      near(info.w, 240, 0.1);
      // Turned: the edge that stays is still at its place. Another slide applies the crop.
      const was = await place(v, '21');
      await start('21');
      const mid = await middle(v, '.pptx-crop-view');
      near(mid.x, was.cx, 1);
      near(mid.y, was.cy, 1);
      const h1 = await middle(v, '.pptx-crop-frame [data-hx="1"][data-hy="0"]');
      const a = (15 * Math.PI) / 180;
      await drag(v, h1, { x: h1.x - 24 * k * Math.cos(a), y: h1.y - 24 * k * Math.sin(a) });
      await go(v, 5);
      await calm(v);
      near((await crop('21')).r, 0.25, 0.01);
      assert.equal(await v.eval(() => !!document.querySelector('.pptx-crop')), false);
    }));

  test('saving while cropping includes the crop; a crop is not lost by a click beside the picture', (h) =>
    edit(h, { slide: 4 }, async (v, host) => {
      await click(v, '20');
      await tool(v, 'arrange');
      await choose(v, 'Crop');
      await press(v, 'ArrowRight');
      await press(v, 'Control+s');
      await calm(v);
      near((await (await saved(host)).shape(S(4), '20')).crop.l, 5 / 240, 0.001);
      await tool(v, 'arrange');
      await choose(v, 'Crop');
      await press(v, 'ArrowRight');
      const away = await place(v, '16');
      await v.page.mouse.click(away.cx, away.cy);
      await calm(v);
      near((await (await saved(host)).shape(S(4), '20')).crop.l, 10 / 240, 0.001);
    }));

  test('cells merged from the last one to the first one: the merged cell is the selected one, also after undo and redo', (h) =>
    edit(h, { slide: 5 }, async (v, host) => {
      await click(v, '10', '4,2');
      await shiftClick(v, '10', '3,1');
      await tool(v, 'table');
      await choose(v, 'Merge cells');
      await calm(v);
      assert.equal(await v.eval(() => document.querySelectorAll('.pptx-sel-cells').length), 1);
      await press(v, 'Control+z');
      await calm(v);
      await press(v, 'Control+y');
      await calm(v);
      await v.page.keyboard.type('Zz');
      await calm(v);
      assert.match(await (await saved(host)).text(S(5), '10', [3, 1]), /Zz$/);
      await press(v, 'Escape');
      await tool(v, 'table');
      await choose(v, 'Split the merged cell');
      await calm(v);
      assert.equal((await (await saved(host)).xml(S(5))).split('gridSpan="2"').length, 2);
    }));

  test('while cropping: the keys of VS Code (Ctrl+S) still reach it; an undo from outside ends the cropping', (h) =>
    edit(h, { slide: 4 }, async (v, host) => {
      const start = async () => {
        await tool(v, 'arrange');
        await choose(v, 'Crop');
        await v.page.waitForSelector('.pptx-crop-frame');
      };
      await click(v, '20');
      await start();
      await press(v, 'ArrowRight');
      await press(v, 'Enter');
      await calm(v);
      await start();
      await v.eval(() => {
        window.reached = [];
        window.addEventListener('keydown', (e) => window.reached.push(e.key));
      });
      await press(v, 'Control+s');
      await press(v, 'F1');
      await press(v, 'ArrowRight');
      assert.deepEqual(await v.eval(() => window.reached.filter((k) => k !== 'Control')), ['s', 'F1']);
      await host.undo(); // the Edit menu of VS Code
      await calm(v);
      assert.equal(await v.eval(() => !!document.querySelector('.pptx-crop')), false, 'the picture is another one now');
      assert.equal(host.done.length, 0);
    }));

  test('what cannot be done says why: objects inside a group are not copied, one object is no group', (h) =>
    edit(h, { slide: 4 }, async (v, host) => {
      await click(v, '12');
      await press(v, 'Enter');
      await copyKey(v, 'copy');
      assert.notEqual(await flash(v), '');
      await click(v, '20');
      await press(v, 'Control+g');
      assert.match(await flash(v), /two or more/);
      await calm(v);
      assert.equal(host.done.length, 0);
    }));
});

H.suite('pptx: comments and slide size (S15, S17)', ({ test }) => {
  const dialogText = async (v, text) => {
    await v.page.waitForSelector('.pptx-dialog textarea');
    await v.eval((text) => (document.querySelector('.pptx-dialog textarea').value = text), text);
    await press(v, 'Control+Enter');
    await calm(v);
  };
  const cards = (v) => v.eval(() => [...document.querySelectorAll('.pptx-comments .docx-comment-card')].map((c) => `${c.classList.contains('docx-comment-answer') ? '> ' : ''}${c.querySelector('strong').textContent}: ${c.querySelector('.docx-comment-text').textContent}`));
  const label = (v) => v.eval(() => document.querySelector('.pptx-comments-btn').getAttribute('aria-label'));
  const act = async (v, name) => {
    await v.eval((name) => {
      const b = [...document.querySelectorAll('.pptx-comments button')].find((b) => (b.getAttribute('aria-label') || b.textContent) === name);
      if (!b) throw new Error(`no "${name}"`);
      b.focus();
      b.click();
    }, name);
    await v.settle();
  };

  test('comments: add, answer, change and delete; the count, undo and the saved file follow; HTML stays text', (h) =>
    edit(h, {}, async (v, host) => {
      assert.equal(await label(v), 'Comments');
      await click(v, '2');
      await press(v, 'Control+Alt+m');
      await v.page.waitForSelector('.pptx-dialog textarea');
      // Without a text it says what is missing.
      await v.eval(() => (document.querySelector('.pptx-dialog input').value = 'Ann Lee'));
      await dialogText(v, '<b>Bold?</b><img src=x onerror=alert(1)>\nLine 2');
      assert.equal(await v.eval(() => document.querySelector('.pptx-comments').hidden), false, 'the panel opens with the new comment');
      assert.deepEqual(await cards(v), ['Ann Lee: <b>Bold?</b><img src=x onerror=alert(1)>\nLine 2']);
      assert.equal(await label(v), 'Comments (1 on this slide)');
      assert.match(await v.eval(() => document.querySelector('.pptx-thumb').getAttribute('aria-label')), /, 1 comment$/);
      await act(v, 'Answer the comment of Ann Lee');
      assert.equal(await v.eval(() => document.querySelector('.pptx-dialog input').value), 'Ann Lee', 'the name is known now');
      await dialogText(v, 'Yes');
      await act(v, 'New comment');
      await dialogText(v, 'Another');
      await v.eval(() => [...document.querySelectorAll('.pptx-comments [aria-label="Change the comment of Ann Lee"]')].at(-1).click());
      await v.page.waitForSelector('.pptx-dialog textarea');
      assert.equal(await v.eval(() => document.querySelector('.pptx-dialog textarea').value), 'Another');
      await dialogText(v, 'Changed');
      assert.deepEqual((await cards(v)).slice(1), ['> Ann Lee: Yes', 'Ann Lee: Changed']);
      // A click on Delete keeps the focus in the panel: the Delete key is not for the object.
      await act(v, 'Delete the comment of Ann Lee');
      await calm(v);
      assert.deepEqual(await cards(v), ['Ann Lee: Changed'], 'with its answer');
      assert.equal(await v.eval(() => !!document.activeElement.closest('.pptx-comments')), true);
      await press(v, 'Delete');
      await calm(v);
      assert.equal(await v.eval(() => !!document.querySelector('.pptx-frame [data-shape="2"]')), true);
      await host.undo();
      await calm(v);
      assert.equal((await cards(v)).length, 3);
      const zip = await JSZip.loadAsync(await host.file());
      assert.match(await zip.file('ppt/comments/comment1.xml').async('string'), /&lt;b&gt;Bold\?/);
      // Another slide has its own.
      await press(v, 'Escape');
      assert.equal(await v.eval(() => document.querySelector('.pptx-comments').hidden), true);
      await v.page.click('.pptx-comments-btn');
      await v.page.click('.pptx-thumb[data-index="1"]');
      await calm(v);
      assert.deepEqual(await cards(v), []);
      assert.equal(await label(v), 'Comments');
    }));

  test('a slow host: what is selected after an action stays selected, and the next keys are for it', (h) =>
    edit(h, { slide: 3, slow: 400 }, async (v, host) => {
      await click(v, '10');
      await press(v, 'Control+r');
      const other = await place(v, '12');
      await v.page.mouse.click(other.cx, other.cy);
      await v.after(2500); // the answer, then the slide
      assert.deepEqual(await selected(v), ['12']);
      await press(v, 'Delete');
      await calm(v);
      assert.deepEqual(host.ops().at(-1), { kind: 'shapeDelete', slide: S(3), shapes: ['12'] });
      // Two copies quickly: the last one is selected.
      await click(v, '11');
      await press(v, 'Control+d');
      await press(v, 'Control+d');
      await calm(v);
      await v.after(900);
      const last = (await (await saved(host)).shapes(S(3))).filter((x) => !x.parent).at(-1).id;
      assert.deepEqual(await selected(v), [last]);
    }));

  test('a slow host: bold and the level right after the click follow the text, twice is back again', (h) =>
    edit(h, { slide: 3, slow: 400 }, async (v, host) => {
      const bold = async () => (await (await saved(host)).paragraphs(S(3), '10')).flatMap((p) => p.runs.map((r) => r.bold));
      assert.deepEqual(await bold(), [true]);
      const r = await place(v, '10');
      await v.page.mouse.click(r.cx, r.cy);
      await press(v, 'Control+b');
      await calm(v);
      await v.after(900);
      assert.deepEqual(await bold(), [false], 'it was bold');
      await press(v, 'Control+b');
      await press(v, 'Control+b');
      await v.page.click('.pptx-tool-indent');
      await v.page.click('.pptx-tool-indent');
      await calm(v);
      await v.after(900);
      assert.deepEqual(await bold(), [false]);
      assert.deepEqual((await (await saved(host)).paragraphs(S(3), '10')).map((p) => p.level), [2]);
    }));

  test('Ctrl+A in a text, in the notes and in the page number is not for VS Code too: its late "select all" would take the letter typed next', (h) =>
    edit(h, {}, async (v) => {
      await v.eval(() => window.addEventListener('keydown', (e) => e.key === 'a' && (window.__reached = (window.__reached ?? 0) + 1)));
      const all = () => v.eval(() => getSelection().toString().replace(/\s+/g, ' ').trim());
      await open(v, '2');
      await press(v, 'Control+a');
      assert.equal(await all(), 'FileStudio Sample Presentation');
      await press(v, 'Escape');
      await v.page.click('.pptx-notes-body');
      await v.settle();
      await press(v, 'Control+a');
      assert.match(await all(), /^Speaker notes .* café\.$/);
      await v.page.click('.pptx-page-input');
      await press(v, 'Control+a');
      await v.page.keyboard.type('3');
      await press(v, 'Enter');
      await v.settle();
      assert.equal(await v.eval(() => document.querySelector('.pptx-page-input').value), '3');
      assert.equal(await v.eval(() => window.__reached), undefined);
    }));

  test('comments: while the panel is open a mark shows the place; a click on it shows the comment; an object below is not touched', (h) =>
    edit(h, {}, async (v) => {
      const marks = () => v.eval(() => {
        const f = document.querySelector('.pptx-frame .pptx-slide').getBoundingClientRect();
        return [...document.querySelectorAll('.pptx-marks .pptx-mark')].map((m) => { const r = m.getBoundingClientRect(); return [m.textContent, Math.round(((r.x - f.x) / f.width) * 960), Math.round(((r.y - f.y) / f.height) * 540)]; });
      });
      for (const text of ['First', 'Second']) {
        await press(v, 'Control+Alt+m');
        await dialogText(v, text);
      }
      const places = await marks();
      assert.deepEqual(places.map((m) => m[0]), ['1', '2']);
      near(places[0][1], 1.25, 1);
      near(places[1][1], 18.25, 1);
      assert.deepEqual(await v.eval(() => [...document.querySelectorAll('.pptx-comments strong')].map((x) => x.dataset.mark)), ['1', '2']);
      await click(v, '2');
      const second = await middle(v, '.pptx-marks .pptx-mark:nth-child(2)');
      await v.page.mouse.click(second.x, second.y);
      await v.settle();
      assert.equal(await v.eval(() => document.activeElement.querySelector('.docx-comment-text')?.textContent), 'Second');
      assert.deepEqual(await selected(v), ['2']);
      await press(v, 'Delete');
      await calm(v);
      assert.equal(await v.eval(() => !!document.querySelector('.pptx-frame [data-shape="2"]')), true, 'the key is not for the object');
      // An edit draws the slide again: the marks stay. Without the panel there are none.
      await v.page.focus('.pptx-stage');
      await press(v, 'ArrowRight');
      await calm(v);
      assert.deepEqual(await marks(), places);
      await v.page.click('.pptx-comments-btn');
      await v.settle();
      assert.deepEqual(await marks(), []);
    }));

  test('comments in the Preview are shown and not changed', async (h) => {
    let bytes;
    await edit(h, {}, async (v, host) => {
      await press(v, 'Control+Alt+m');
      await dialogText(v, 'Seen in the Preview');
      bytes = await host.file();
    });
    const host = await pptxEditHost('deck.pptx', bytes, {});
    try {
      await h.use(host, { width: 1200, height: 800, before: host.before }, async (v) => {
        assert.equal(await label(v), 'Comments (1 on this slide)');
        await v.page.click('.pptx-comments-btn');
        await v.settle();
        assert.match((await cards(v)).join(), /: Seen in the Preview$/);
        assert.deepEqual(await v.eval(() => [...document.querySelectorAll('.pptx-comments button')].map((b) => b.getAttribute('aria-label'))), ['Close the comments']);
        assert.match(await v.eval(() => document.querySelector('.pptx-comments').textContent), /Choose Edit to answer/);
        await press(v, 'ArrowRight');
        await v.settle();
        assert.deepEqual(await cards(v), []);
      });
    } finally {
      host.dispose();
    }
  });

  test('slide size: 4:3 and back; the slide, the strip and the sizes of objects follow, also with undo', (h) =>
    edit(h, {}, async (v, host) => {
      const ratio = () => v.eval(() => {
        const r = document.querySelector('.pptx-frame .pptx-slide').getBoundingClientRect();
        const t = document.querySelector('.pptx-thumb-pic').getBoundingClientRect();
        return [r.width / r.height, t.width / t.height].map((x) => Math.round(x * 100) / 100);
      });
      assert.deepEqual(await ratio(), [1.78, 1.77]);
      const size = async (kind, way) => {
        await press(v, 'Escape');
        await tool(v, 'slide');
        await choose(v, 'Slide size…');
        await v.page.waitForSelector('.pptx-dialog select');
        await v.page.select('.pptx-dialog select', kind);
        if (way) await v.page.click(`.pptx-dialog input[value="${way}"]`);
      };
      const title = async () => (await place(v, '2')).w / (await v.eval(() => document.querySelector('.pptx-frame .pptx-slide').getBoundingClientRect().width));
      const before = await title();
      await size('1');
      await press(v, 'Control+Enter');
      await calm(v);
      await calm(v);
      assert.deepEqual(await ratio(), [1.33, 1.33]);
      assert.ok(Math.abs((await title()) - before) < 0.01, 'as wide as before, seen from the slide');
      assert.match(await (await saved(host)).xml('ppt/presentation.xml'), /<p:sldSz cx="9144000" cy="6858000" type="screen4x3"\/>/);
      await host.undo();
      await calm(v);
      await calm(v);
      assert.deepEqual(await ratio(), [1.78, 1.77]);
      // An own size in centimetres, out of range first.
      await size('1', 'keep');
      await v.eval(() => {
        const field = document.querySelector('.pptx-dialog [aria-label="Width in centimetres"]');
        field.value = '20';
        field.dispatchEvent(new Event('input', { bubbles: true }));
        document.querySelector('.pptx-dialog [aria-label="Height in centimetres"]').value = '20';
      });
      assert.equal(await v.eval(() => document.querySelector('.pptx-dialog select').value), '-1');
      await press(v, 'Control+Enter');
      await calm(v);
      await calm(v);
      assert.deepEqual(await ratio(), [1, 1]);
      assert.equal(host.ops().at(-1).scale, false);
    }));

  test('comments: the panel keeps its own keys: its text is copied, no object is cut, the arrows scroll the list', (h) =>
    edit(h, {}, async (v, host) => {
      await click(v, '2');
      await press(v, 'Control+Alt+m');
      await dialogText(v, 'Copy me\n'.repeat(60));
      await click(v, '2');
      await v.page.click('.pptx-comments .docx-comment-who');
      const send = (type) => v.eval((type) => {
        const text = document.querySelector('.pptx-comments .docx-comment-text');
        getSelection().selectAllChildren(text);
        const e = new ClipboardEvent(type, { clipboardData: new DataTransfer(), bubbles: true, cancelable: true });
        text.dispatchEvent(e);
        return e.clipboardData.types.length;
      }, type);
      const before = host.ops().length;
      assert.equal(await send('copy'), 0, 'the browser copies the selected text');
      assert.equal(await send('cut'), 0);
      await calm(v);
      assert.equal(host.ops().length, before);
      await v.page.focus('.pptx-comments');
      await press(v, 'ArrowDown');
      await calm(v);
      assert.deepEqual(await v.eval(() => [document.querySelector('.pptx-page-input').value, document.querySelector('.pptx-comments').scrollTop > 0]), ['1', true]);
    }));

  test('comments: Ctrl+Alt+M also works while a text or the notes are open', (h) =>
    edit(h, {}, async (v) => {
      const dialog = () => v.eval(() => !!document.querySelector('.pptx-dialog textarea'));
      await open(v, '2');
      await press(v, 'Control+Alt+m');
      await v.settle();
      assert.equal(await dialog(), true, 'in a text');
      await press(v, 'Escape');
      await v.page.click('.pptx-notes-body');
      await press(v, 'Control+Alt+m');
      await v.settle();
      assert.equal(await dialog(), true, 'in the notes');
      await press(v, 'Escape');
    }));

  test('comments: after another name, the own name can be chosen again', (h) =>
    edit(h, {}, async (v, host) => {
      const write = async (name) => {
        await press(v, 'Control+Alt+m');
        await v.page.waitForSelector('.pptx-dialog textarea');
        const was = await v.eval((name) => {
          const field = document.querySelector('.pptx-dialog input');
          const old = field.value;
          if (name) field.value = name;
          return old;
        }, name);
        await dialogText(v, 'x');
        return was;
      };
      const own = await write('Somebody Else');
      assert.equal(await write(own), 'Somebody Else');
      assert.equal(await write(), own);
    }));

  test('a dialog without a text field: a cut and a paste do not reach the notes behind it', (h) =>
    edit(h, {}, async (v, host) => {
      await v.page.click('.pptx-notes-body');
      await v.page.keyboard.type('Some notes');
      await calm(v);
      await press(v, 'Control+a');
      const notes = () => v.eval(() => document.querySelector('.pptx-notes .pptx-editor').innerText.trim());
      const old = await notes();
      await tool(v, 'slide');
      await choose(v, 'Slide size…');
      await v.page.waitForSelector('.pptx-dialog select');
      for (const type of ['cut', 'paste']) {
        await v.eval((type) => {
          const clipboardData = new DataTransfer();
          if (type === 'paste') clipboardData.setData('text/plain', 'PASTED');
          document.querySelector('.pptx-notes .pptx-editor p').dispatchEvent(new ClipboardEvent(type, { clipboardData, bubbles: true, cancelable: true }));
        }, type);
        await calm(v);
        assert.equal(await notes(), old, type);
      }
      await press(v, 'Escape');
    }));
});
