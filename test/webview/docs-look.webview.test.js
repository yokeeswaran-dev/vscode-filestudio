// The look of Word, PDF and PowerPoint, and the pages without a file (loading, password, error, empty): "More" menu and
// side panel of a narrow panel, quiet loading, one action.
'use strict';
const assert = require('node:assert/strict');
const H = require('./harness');
const F = require('./fixtures');

const pdf = () => H.pdfHost('sample.pdf', () => H.sample('sample.pdf'));
const pptx = () => H.pptxHost('sample.pptx', () => H.sample('sample.pptx'));
const ready = (view) => view.page.waitForSelector('.pdfViewer .page canvas');
/** The init message (or the reply to 'ready') of a host, changed. */
const changed = (host, fn) => {
  const receive = host.receive;
  host.receive = async (m) => (m.type === 'ready' ? (await receive(m)).map(fn) : receive(m));
  return host;
};
const resize = async (view, width) => {
  await view.page.setViewport({ width, height: 800, deviceScaleFactor: 1 });
  await view.after(300);
};
/** The side panels of both formats, with their button, the file beside them and an entry of them. */
const SIDES = [
  { host: pdf, panel: '.pdf-sidebar', button: 'button[aria-label="Outline"]', file: '.pdf-container', entry: '.pdf-outline-link' },
  { host: pptx, panel: '.pptx-thumbs', button: '[aria-label="Slide thumbnails"]', file: '.pptx-stage', entry: '#pptx-thumb-2' },
];
/** Is the panel open (and does its button say the same)? */
const sideOpen = (view, side) =>
  view.eval(({ panel, button }) => {
    const open = !document.querySelector(panel).hidden;
    return String(open) === document.querySelector(button).getAttribute('aria-pressed') ? open : 'the button says something else';
  }, side);
const openSide = async (view, side) => {
  await view.page.waitForSelector(`${side.button}:not(:disabled)`);
  if (!(await sideOpen(view, side))) await view.page.click(side.button);
};
const menu = (view) =>
  view.eval(() => [...document.querySelectorAll('.fv-menu-item')].map((e) => [e.querySelector('.fv-menu-label').textContent, e.querySelector('.fv-menu-hint').textContent, e.getAttribute('aria-checked')]));

H.suite('Word, PDF and PowerPoint: look', ({ test }) => {
  test('a narrow panel: the "More" menu has the tools that the bar has no room for; keys, Escape and a click work', (h) =>
    h.use(pdf(), { width: 420 }, async (view) => {
      await ready(view);
      const { page } = view;
      assert.equal(await view.eval(() => document.querySelector('.fv-bar').offsetHeight), 48, 'one line of tools');
      await page.focus('.fv-more');
      await page.keyboard.press('Enter');
      const items = await menu(view);
      assert.deepEqual(items.map((i) => i[0]), ['Zoom out', `Reset zoom (${await view.page.$eval('.pdf-zoom-label', (e) => e.textContent)})`, 'Zoom in', 'Fit width', 'Fit page']);
      assert.equal(items[1][1], 'Ctrl+0');
      const focused = () => view.eval(() => document.activeElement.textContent || document.activeElement.getAttribute('aria-label'));
      assert.match(await focused(), /^Zoom out/);
      await page.keyboard.press('End');
      assert.match(await focused(), /^Fit page/, 'End moves in the menu, not in the pages');
      await page.keyboard.press('Escape');
      assert.deepEqual([await focused(), await menu(view)], ['More', []]);
      await page.click('.fv-more');
      await page.keyboard.press('End');
      await page.keyboard.press('Enter');
      assert.equal(await page.$eval('[aria-label="Fit page"]', (e) => e.getAttribute('aria-pressed')), 'true');
      await page.click('.fv-more');
      assert.equal((await menu(view))[4][2], 'true', 'the menu shows what is on');
    }));

  // (the switch Preview | Edit of a PDF stays away until the host says whether the file can be edited)
  test('a wide panel has every tool in the bar and no "More"', async (h) => {
    for (const host of [pdf(), pptx()]) {
      await h.use(host, { width: 900 }, async (view) => {
        assert.deepEqual(await view.eval(() => [...document.querySelectorAll('.fv-bar:not([hidden]) button')].filter((b) => !b.offsetParent && !b.closest('.pdf-modes, [hidden]')).map((b) => b.title)), ['More']);
      });
    }
  });

  test('PowerPoint at 220 px: previous / next slide, zoom, notes and comments are in "More"', (h) =>
    h.use(pptx(), { width: 220 }, async (view) => {
      await view.page.click('.fv-more');
      assert.deepEqual((await menu(view)).map((i) => i[0].replace(/\d+/, 'N')), ['Previous slide', 'Next slide', 'Zoom out', 'Zoom in', 'Fit slide to window (N%)', 'Speaker notes', 'Comments']);
      await view.eval(() => document.querySelectorAll('.fv-menu-item')[1].click());
      assert.equal(await view.page.$eval('.pptx-page-input', (e) => e.value), '2');
    }));

  test('a narrow panel: the outline and the thumbnails lie over the file and close after a choice', async (h) => {
    await h.use(pdf(), { width: 420 }, async (view) => {
      await view.page.waitForSelector('button[aria-label="Outline"]:not(:disabled)');
      const width = () => view.page.$eval('.pdf-main', (e) => e.offsetWidth);
      const before = await width();
      await view.page.click('button[aria-label="Outline"]');
      assert.equal(await width(), before, 'the pages keep their width');
      await view.page.click('.pdf-outline > ul > li:nth-child(3) > .pdf-outline-row > .pdf-outline-link');
      await view.page.waitForFunction(() => document.querySelector('.pdf-page-input').value === '3');
      assert.equal(await view.page.$eval('.pdf-sidebar', (e) => e.hidden), true);
    });
    await h.use(pptx(), { width: 420 }, async (view) => {
      await view.page.click('[aria-label="Slide thumbnails"]');
      await view.page.click('#pptx-thumb-2');
      assert.deepEqual(await view.eval(() => [document.querySelector('.pptx-thumbs').hidden, document.querySelector('.pptx-page-input').value]), [true, '3']);
    });
  });

  test('the "More" menu stays open for zoom steps and shows the zoom; Ctrl+= works in it', async (h) => {
    for (const [host, value] of [[pdf(), 1], [pptx(), 2]]) {
      await h.use(host, { width: 420 }, async (view) => {
        if (value === 1) await ready(view);
        await view.page.click('.fv-more');
        const zoom = async () => Number(/\((\d+)%\)/.exec((await menu(view)).map((i) => i[0])[value === 1 ? 1 : 2])?.[1]);
        const seen = [await zoom()];
        for (const step of ['click', 'click', 'key']) {
          if (step === 'click') await view.eval(() => [...document.querySelectorAll('.fv-menu-item')].find((e) => /^Zoom in/.test(e.textContent)).click());
          else {
            await view.page.keyboard.down('Control');
            await view.page.keyboard.press('Equal');
            await view.page.keyboard.up('Control');
          }
          await view.after(100);
          seen.push(await zoom());
        }
        assert.ok(seen.every((z, i) => z > (seen[i - 1] ?? 0)), JSON.stringify(seen));
      });
    }
  });

  test('PDF: "More" is off until the PDF is there', (h) =>
    h.use(H.pdfHost('locked.pdf', () => F.pdf([{ lines: ['x'] }], 'open')), { width: 420 }, async (view) => {
      await view.page.waitForSelector('.pdf-password');
      assert.equal(await view.page.$eval('.fv-more', (e) => e.disabled), true);
      await view.page.keyboard.type('open');
      await view.page.keyboard.press('Enter');
      await ready(view);
      await view.page.click('.fv-more');
      assert.equal(await view.eval(() => document.querySelectorAll('.fv-menu-item[aria-disabled="true"]').length), 0);
    }));

  test('a side panel that is open in a wide panel does not cover the file in a narrow one, and comes back', async (h) => {
    for (const side of SIDES) {
      await h.use(side.host(), { width: 900 }, async (view) => {
        await openSide(view, side);
        await view.after(700); // saved
        await resize(view, 420);
        assert.equal(await sideOpen(view, side), false, `${side.panel} after a resize`);
        await openSide(view, side);
        await view.page.click(side.entry);
        await view.after(700);
        assert.equal(await sideOpen(view, side), false, 'closed after a choice');
        await resize(view, 900);
        assert.equal(await sideOpen(view, side), true, 'the choice in the narrow panel is not saved');
        await resize(view, 420);
        await view.reload();
        await view.page.waitForSelector(`${side.button}:not(:disabled)`);
        await view.after(700);
        assert.equal(await sideOpen(view, side), false, 'opened in a narrow panel');
        await resize(view, 900);
        assert.equal(await sideOpen(view, side), true);
        await view.page.click(side.button);
        await view.after(700);
        await resize(view, 420);
        await resize(view, 900);
        assert.equal(await sideOpen(view, side), false, 'closed by the user in a wide panel');
      });
    }
  });

  test('a side panel over the file closes with Escape (the focus goes to its button) and a click beside it', async (h) => {
    for (const side of SIDES) {
      await h.use(side.host(), { width: 420 }, async (view) => {
        await openSide(view, side);
        await view.page.focus(side.panel === '.pdf-sidebar' ? side.entry : side.panel);
        await view.page.keyboard.press('Escape');
        assert.equal(await sideOpen(view, side), false, 'Escape');
        assert.equal(await view.eval((b) => document.activeElement === document.querySelector(b), side.button), true);
        await openSide(view, side);
        await view.page.mouse.click(400, 400);
        assert.equal(await sideOpen(view, side), false, 'click');
      });
      await h.use(side.host(), { width: 900 }, async (view) => {
        await openSide(view, side);
        await view.page.focus(side.file === '.pdf-container' ? side.file : '.pptx-app');
        await view.page.keyboard.press('Escape');
        await view.page.click(side.file);
        assert.equal(await sideOpen(view, side), true, 'a panel beside the file stays');
      });
    }
  });

  test('a narrow panel: Enter and Space choose a thumbnail; Find closes the outline', async (h) => {
    await h.use(pptx(), { width: 420 }, async (view) => {
      for (const [key, slide] of [['Enter', '2'], ['Space', '3']]) {
        await openSide(view, SIDES[1]);
        await view.page.focus('.pptx-thumbs');
        await view.page.keyboard.press('ArrowDown');
        await view.page.keyboard.press(key);
        assert.deepEqual([await sideOpen(view, SIDES[1]), await view.page.$eval('.pptx-page-input', (e) => e.value)], [false, slide]);
        assert.equal(await view.eval(() => document.activeElement.className), 'pptx-app');
      }
    });
    await h.use(pdf(), { width: 420 }, async (view) => {
      await openSide(view, SIDES[0]);
      await view.page.click('.pdf-toolbar [aria-label="Find"]');
      assert.equal(await sideOpen(view, SIDES[0]), false);
      assert.match(await view.eval(() => document.activeElement.className), /pdf-find-input/);
    });
  });

  test('PowerPoint: a hidden slide in a narrow panel: the badge stays in its place and keeps its name', async (h) => {
    for (const width of [220, 300, 320, 420]) {
      await h.use(pptx(), { width }, async (view) => {
        await view.page.focus('.pptx-app');
        for (let i = 0; i < 6; i++) await view.page.keyboard.press('PageDown');
        const s = await view.eval(() => {
          const badge = document.querySelector('.pptx-hidden-badge');
          return { text: badge.textContent, right: badge.getBoundingClientRect().right, left: badge.getBoundingClientRect().left, group: document.querySelector('.pptx-group-slides').getBoundingClientRect().right, more: document.querySelector('.fv-more').getBoundingClientRect().left };
        });
        assert.equal(s.text, 'Hidden');
        assert.ok(s.left >= s.group && s.right <= s.more, `@${width} ${JSON.stringify(s)}`);
      });
    }
  });

  test('PDF: opens at the very top, with the gap above page 1, also after a reload', (h) =>
    h.use(pdf(), {}, async (view) => {
      const gap = async () => {
        await ready(view);
        await view.after(900);
        return view.eval(() => Math.round(document.querySelector('.pdfViewer .page').getBoundingClientRect().top - document.querySelector('.pdf-container').getBoundingClientRect().top));
      };
      assert.equal(await gap(), 16);
      for (const width of [420, 700, 330, 1000, 420]) await resize(view, width);
      assert.equal(await gap(), 16, 'after a few resizes');
      await view.reload();
      assert.equal(await gap(), 16, 'after a reload');
      await view.page.setViewport({ width: 900, height: 800, deviceScaleFactor: 1 });
      await view.page.click('.pdf-toolbar [aria-label="Fit page"]');
      await gap();
      const [top, bottom, end] = await view.eval(() => {
        const page = document.querySelector('.pdfViewer .page').getBoundingClientRect();
        const room = document.querySelector('.pdf-container').getBoundingClientRect();
        return [page.top - room.top, page.bottom, room.bottom];
      });
      assert.ok(top >= -2 && bottom <= end, `Fit page shows the whole page: ${[top, bottom, end]}`);
    }));

  test('PDF: no focus ring when the file opens; a ring when the keyboard comes back to the pages', (h) =>
    h.use(pdf(), {}, async (view) => {
      await ready(view);
      const ring = () => view.eval(() => [document.activeElement.className.includes('pdf-container'), getComputedStyle(document.querySelector('.pdf-container')).outlineStyle]);
      assert.deepEqual(await ring(), [true, 'none']);
      await view.page.keyboard.down('Shift');
      await view.page.keyboard.press('Tab');
      await view.page.keyboard.up('Shift');
      await view.page.keyboard.press('Tab');
      assert.deepEqual(await ring(), [true, 'solid']);
    }));

  test('PDF: a page and a link on a page have a 2px ring when the keyboard comes to them', (h) =>
    h.use(pdf(), {}, async (view) => {
      await ready(view);
      await view.page.waitForSelector('.annotationLayer .linkAnnotation a');
      const rings = {};
      for (let i = 0; i < 12 && Object.keys(rings).length < 2; i++) {
        await view.page.keyboard.press('Tab');
        const [kind, ring] = await view.eval(() => { const s = getComputedStyle(document.activeElement); return [document.activeElement.closest('.annotationLayer a, .textLayer')?.tagName, `${s.outlineWidth} ${s.outlineStyle}`]; });
        if (kind) rings[kind] = ring;
      }
      assert.deepEqual(rings, { DIV: '2px solid', A: '2px solid' });
    }));

  test('a PDF with a password asks for it, says when it is wrong, and opens', (h) =>
    h.use(H.pdfHost('locked.pdf', () => F.pdf([{ lines: ['Secret text'] }], 'open')), {}, async (view) => {
      const { page } = view;
      await page.waitForSelector('.pdf-password');
      assert.match(await page.$eval('.pdf-password', (e) => e.textContent), /This PDF is locked.*Enter its password/);
      const tools = () => view.eval(() => [document.querySelector('.pdf-toolbar').offsetHeight, [...document.querySelectorAll('.pdf-toolbar :is(button, input)')].filter((e) => e.checkVisibility({ visibilityProperty: true })).length > 0]);
      assert.deepEqual(await tools(), [48, false], 'an empty bar');
      await page.keyboard.type('no');
      await page.keyboard.press('Enter');
      await page.waitForSelector('.pdf-password-input[aria-invalid="true"]');
      assert.match(await page.$eval('.pdf-password', (e) => e.textContent), /password is incorrect/);
      await page.keyboard.type('open');
      await page.click('.pdf-password .fv-btn');
      await page.waitForFunction(() => /Secret text/.test(document.querySelector('.textLayer')?.textContent ?? ''));
      assert.deepEqual(await tools(), [48, true]);
      assert.ok(!(await view.posted('log')).some((m) => /"open"/.test(JSON.stringify(m))));
    }));

  test('the loading message comes after 150 ms (transparent before), also with Reduce Motion', (h) =>
    h.use(pdf(), {}, async (view) => {
      const read = () =>
        view.eval(() => {
          const el = document.body.appendChild(Object.assign(document.createElement('p'), { className: 'fv-boot-message' }));
          const s = getComputedStyle(el);
          const out = [s.animationName, s.animationDelay, s.opacity];
          el.remove();
          return out;
        });
      assert.deepEqual(await read(), ['fv-appear', '0.15s', '0']);
      await view.eval(() => document.body.classList.add('vscode-reduce-motion'));
      assert.deepEqual(await read(), ['fv-appear', '0.15s', '0']);
    }));

  test('an error has a title, the reason, one action, and details that stay closed; a low panel can scroll to them', async (h) => {
    const error = (text) => changed(H.csvHost('a.csv', 'a'), () => ({ type: 'error', message: 'The reason.', detail: 'stack\n'.repeat(80), canReopenAsText: text }));
    for (const [text, action] of [[true, 'reopenAsText'], [false, 'revealInExplorer']]) {
      await h.use(error(text), { width: 300, height: 260 }, async (view) => {
        const s = await view.eval(() => {
          const e = document.querySelector('.fv-error');
          e.querySelector('details').open = true;
          const app = document.getElementById('app');
          app.scrollTop = 1e6;
          return { text: e.textContent, buttons: e.querySelectorAll('button').length, seen: e.querySelector('pre').getBoundingClientRect().bottom <= innerHeight, wide: app.scrollWidth > app.clientWidth, focus: document.activeElement === e.querySelector('button') };
        });
        assert.match(s.text, /This file cannot be shown.*The reason\..*is not changed/s);
        assert.deepEqual([s.buttons, s.seen, s.wide, s.focus], [1, true, false, true]);
        await view.page.click('.fv-error button');
        assert.equal((await view.posted(action)).length, 1);
      });
    }
  });

  test('empty files say so: Word (no text, 0 bytes) and PowerPoint (tools that do nothing are off)', async (h) => {
    for (const build of [() => F.docx(''), () => Buffer.alloc(0)]) {
      await h.use(H.docxHost('empty.docx', build), {}, async (view) => {
        assert.match(await view.page.$eval('.fv-empty', (e) => e.textContent), /This document is empty/);
      });
    }
    await h.use(changed(pptx(), (m) => ({ ...m, deck: { ...m.deck, slides: [], slideCount: 0 } })), {}, async (view) => {
      assert.match(await view.page.$eval('.fv-empty', (e) => e.textContent), /This presentation is empty/);
      assert.deepEqual(await view.eval(() => [...document.querySelectorAll('.fv-bar:not([hidden]) button:not(:disabled)')].filter((b) => !b.closest('[hidden]')).map((b) => b.title)), ['More']);
    });
  });
});
