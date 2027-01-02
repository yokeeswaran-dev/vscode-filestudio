// Keys in dialogs of several formats: Tab stays in the box, and Escape closes the box that has the focus.
'use strict';
const assert = require('node:assert/strict');
const H = require('./harness');
const F = require('../unit/helpers/pdf-files');
const { realHost } = require('./md-real-host');

const inBox = (view, sel) => view.eval((s) => !!document.querySelector(s)?.contains(document.activeElement), sel);

H.suite('keys in dialogs', ({ test }) => {
  test('Markdown, front matter: Tab and Shift+Tab stay in the box, Escape closes it', async (h) => {
    await h.use(realHost('front.md', '---\ntitle: a\n---\n\n# One\n\ntext\n'), { width: 1000, height: 700 }, async (view) => {
      await view.eval(() => [...document.querySelectorAll('.md-modes button')].find((b) => b.textContent.trim() === 'Edit').click());
      await view.page.waitForSelector('.md-wysiwyg:not([hidden]) .ProseMirror');
      await view.settle();
      await view.eval(() => [...document.querySelectorAll('.md-toolbar button')].find((b) => b.textContent.trim() === 'Tools').click());
      await view.eval(() => [...document.querySelectorAll('.fv-menu-item')].find((b) => b.textContent.includes('Front matter')).click());
      await view.page.waitForSelector('.md-box');
      const count = await view.eval(() => document.querySelectorAll('.md-box :is(input, button)').length);
      for (const shift of [false, true]) {
        if (shift) await view.page.keyboard.down('Shift');
        for (let i = 0; i <= count; i++) {
          await view.page.keyboard.press('Tab');
          assert.equal(await inBox(view, '.md-box'), true, `Tab ${i + 1}${shift ? ' with Shift' : ''}`);
        }
        if (shift) await view.page.keyboard.up('Shift');
      }
      await view.page.keyboard.press('Escape');
      assert.equal(await view.page.$('.md-box'), null);
    });
  });

  test('PDF: Escape on a button of a dialog closes the dialog first, then the find bar behind it', async (h) => {
    await h.use(H.pdfEditHost('keys.pdf', async () => F.rich()), { width: 1000, height: 800 }, async (view) => {
      await view.page.waitForSelector('.pdfViewer .page[data-loaded="true"]');
      await view.eval(() => [...document.querySelectorAll('.pdf-modes button')].find((b) => b.textContent.trim() === 'Edit').click());
      await view.page.waitForSelector('.pe-page');
      await view.page.keyboard.down('Control');
      await view.page.keyboard.press('f');
      await view.page.keyboard.up('Control');
      const find = () => view.eval(() => !document.querySelector('.pdf-findbar').hidden);
      assert.equal(await find(), true);
      await view.eval(() => document.querySelector('.pe-tools button[aria-label="Add signature"]').click());
      await view.page.waitForSelector('.pe-dialog');
      await view.page.keyboard.press('Tab');
      assert.equal(await view.eval(() => document.activeElement instanceof HTMLButtonElement && !!document.activeElement.closest('.pe-dialog')), true);
      await view.page.keyboard.press('Escape');
      assert.deepEqual([await view.page.$('.pe-dialog'), await find()], [null, true]);
      await view.page.keyboard.press('Escape');
      assert.equal(await find(), false);
    });
  });
});
