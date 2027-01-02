// The Word editor in the real webview with the real engine behind a mock host (docx-host.js): typing, input methods,
// formats, lists, find and replace, tables, pictures, links, headers, tracked changes, undo, refused edits, a slow host.
// After every step the page must show exactly what the engine has (`same`): no text lives only on the screen.
'use strict';
const assert = require('node:assert/strict');
const H = require('./harness');
const { docxEditHost } = require('./docx-host');
const X = require('../docx-fixtures');
const JSZip = require('jszip');

const { p, t, li, cell, table } = X;
const EVERYTHING = () => X.makeDocx();
const THREE = () => X.makeDocx({ body: p(t('Alpha beta gamma')) + p(t('Second line')) + p(t('Third')) });
const EDITOR = '.docx-edit-page .docx-part[data-kind="body"]';

/** Opens a document in the editor. */
const edit = (h, build, opts, fn) => {
  const host = docxEditHost('letter.docx', build, opts);
  return h.use(host, { width: 1200, height: 800, ...opts }, async (v) => {
    await v.page.click('.docx-mode-btn[data-mode="edit"]');
    await v.page.waitForSelector(EDITOR);
    await v.settle();
    await fn(v, host);
    await same(v, host);
  });
};

/** Puts the caret (or a selection) into the text. */
const caret = (v, text, { end = false, all = false, to = '' } = {}) =>
  v.page.evaluate(
    (text, end, all, to) => {
      const find = (what) => {
        const walk = document.createTreeWalker(document.querySelector('.docx-edit-page'), NodeFilter.SHOW_TEXT);
        for (let n = walk.nextNode(); n; n = walk.nextNode()) if (n.data.includes(what)) return [n, n.data.indexOf(what)];
        throw new Error(`"${what}" is not on the page`);
      };
      const [n, i] = find(text);
      n.parentElement.scrollIntoView({ block: 'center' });
      n.parentElement.closest('.docx-part').focus({ preventScroll: true });
      const [m, j] = to ? find(to) : [n, i];
      const last = to ? j + to.length : i + text.length;
      if (all || to) getSelection().setBaseAndExtent(n, i, m, last);
      else getSelection().collapse(n, end ? i + text.length : i);
    },
    text, end, all, to,
  );

/** Until typed text is sent (it waits for a pause) and every answer is shown. */
const calm = async (v) => {
  await v.settle();
  await v.after(620);
  await v.settle();
};
const press = async (v, keys) => {
  const list = keys.split('+');
  const key = list.pop();
  for (const k of list) await v.page.keyboard.down(k);
  await v.page.keyboard.press(key);
  for (const k of list.reverse()) await v.page.keyboard.up(k);
};
/** The text of the paragraphs of the body. */
const lines = (v) => v.page.evaluate((sel) => [...document.querySelectorAll(`${sel} [data-n]`)].map((el) => el.textContent), EDITOR);
/** The caret: the text before it in its paragraph. */
const before$ = (v) =>
  v.page.evaluate(() => {
    const s = getSelection();
    const el = (s.focusNode instanceof Element ? s.focusNode : s.focusNode.parentElement).closest('[data-n]');
    const r = document.createRange();
    r.setStart(el, 0);
    r.setEnd(s.focusNode, s.focusOffset);
    return r.toString();
  });
/** A button of the format bar, a menu item, a button of a dialog. */
const tool = async (v, name) => {
  await v.page.evaluate((name) => {
    const all = [...document.querySelectorAll('.docx-tools button, .docx-pic-tools button')];
    const btn = all.find((b) => b.offsetParent && (b.getAttribute('aria-label') || b.textContent).startsWith(name));
    if (!btn) throw new Error(`no tool "${name}": ${all.map((b) => b.getAttribute('aria-label') || b.textContent)}`);
    btn.dispatchEvent(new MouseEvent('mousedown', { bubbles: true, cancelable: true }));
    btn.click();
  }, name);
  await v.settle();
};
const item = async (v, name) => {
  await v.page.waitForSelector('.fv-menu-item, .docx-dialog');
  await v.page.evaluate((name) => {
    const all = [...document.querySelectorAll('.fv-menu-item')];
    const btn = all.find((b) => (b.querySelector('.fv-menu-label')?.textContent ?? b.textContent).startsWith(name));
    if (!btn) throw new Error(`no item "${name}": ${all.map((b) => b.textContent)}`);
    btn.click();
  }, name);
  await v.settle();
};
const status = (v) => v.page.$eval('.docx-status', (el) => el.textContent);
const last = (host) => host.ops[host.ops.length - 1];
/** The main part of the file as it would be saved now. */
const xml = async (host, part = 'word/document.xml') => (await JSZip.loadAsync(await host.build())).file(part)?.async('string');

/** The page shows what the engine has. */
async function same(v, host) {
  await calm(v);
  const parts = host.engine.model().parts.map((q) => q.blocks.map((b) => b.html).join('')).filter(Boolean);
  const [shown, want] = await v.page.evaluate((parts) => {
    const plain = (root) => {
      for (const el of root.querySelectorAll('*')) {
        for (const name of ['contenteditable', 'src', 'draggable', 'tabindex', 'aria-readonly', 'aria-label', 'role', 'title', 'alt', 'width', 'height', 'spellcheck', 'rel', 'target']) el.removeAttribute(name);
        for (const { name } of [...el.attributes]) if (name.startsWith('data-dx')) el.removeAttribute(name);
        if (el.getAttribute('class') === '') el.removeAttribute('class');
        const css = el.getAttribute('style');
        if (css !== null) {
          el.removeAttribute('style');
          const probe = document.createElement('i');
          probe.style.cssText = css;
          for (const k of ['width', 'height', 'aspect-ratio']) probe.style.removeProperty(k);
          // (the page mixes the colours of the file with the paper: --docx-ink)
          if (probe.style.color) probe.style.setProperty('--docx-ink', probe.style.color);
          probe.style.removeProperty('color');
          el.classList.remove('docx-ink');
          if (!el.classList.length) el.removeAttribute('class');
          if (probe.style.cssText) el.setAttribute('style', probe.style.cssText);
        }
      }
      root.normalize();
      // (the order of attributes has no meaning)
      return [...root.children].map(function show(el) {
        const attrs = [...el.attributes].map((a) => `${a.name}=${a.value}`).sort().join(' ');
        // (a style has no order either)
        const at = attrs.indexOf('style=');
        if (at >= 0) return `<${el.localName} ${attrs.slice(0, at)}${attrs.slice(at + 6).split(/; ?/).filter(Boolean).sort().join(';')}>${[...el.childNodes].map((n) => (n instanceof Element ? show(n) : n.textContent)).join('')}</>`;
        return `<${el.localName} ${attrs}>${[...el.childNodes].map((n) => (n instanceof Element ? show(n) : n.textContent)).join('')}</>`;
      });
    };
    const page = [...document.querySelectorAll('.docx-edit-page .docx-part')].map((el) => plain(el.cloneNode(true)));
    const doc = parts.map((html) => plain(new DOMParser().parseFromString(html, 'text/html').body));
    return [page.sort(), doc.sort()]; // (the header stands before the text)
  }, parts);
  assert.deepEqual(shown, want);
}

const HEADINGS = () => {
  const head = (text, n) => p(t(text), `<w:outlineLvl w:val="${n}"/>`);
  const fill = Array.from({ length: 30 }, (_, i) => p(t(`Line ${i}`))).join('');
  return X.makeDocx({ body: p(t('One'), '<w:pStyle w:val="berschrift1"/>') + fill + head('One a', 1) + fill + head('One b', 1) + fill + head('Two', 0) + fill + p(t('Two'), '<w:pStyle w:val="berschrift1"/>') + fill });
};
/** The lines of the outline that are shown, '>' = one level, '*' = the marked one. */
const outline = (v) =>
  v.page.evaluate(() => [...document.querySelectorAll('.docx-outline .pdf-outline-link')].filter((el) => el.offsetParent).map((el) => {
    let deep = '';
    for (let ul = el.closest('ul').parentElement.closest('ul'); ul; ul = ul.parentElement.closest('ul')) deep += '>';
    return `${deep}${el.textContent}${el.hasAttribute('aria-current') ? '*' : ''}`;
  }));

H.suite('Word editor', ({ test }) => {
  test('outline: lists the headings in Preview and Edit, goes to them, follows edits, folds', async (h) => {
    const host = docxEditHost('letter.docx', HEADINGS);
    await h.use(host, { width: 1000, height: 600 }, async (v) => {
      const go = (text, nth = 0) => v.page.evaluate((text, nth) => [...document.querySelectorAll('.docx-outline .pdf-outline-link')].filter((el) => el.textContent === text)[nth].click(), text, nth);
      const topOf = (text) => v.page.evaluate((text) => {
        const view = document.querySelector('.docx-view:not([hidden])');
        const el = [...view.querySelectorAll('h1, p')].find((x) => x.textContent === text);
        return Math.round(el.getBoundingClientRect().top - view.getBoundingClientRect().top);
      }, text);
      assert.equal(await v.page.$eval('.docx-outline', (el) => el.hidden), true, 'closed at first');
      await v.page.click('.docx-outline-btn');
      await v.settle();
      assert.deepEqual(await outline(v), ['One*', 'Two'], 'the Preview knows the heading styles');
      await v.page.click('.docx-mode-btn[data-mode="edit"]');
      await v.page.waitForSelector(EDITOR);
      await calm(v);
      assert.deepEqual(await outline(v), ['One*', '>One a', '>One b', 'Two', 'Two']);
      await go('One b');
      await v.after(700);
      assert.deepEqual(await outline(v), ['One', '>One a', '>One b*', 'Two', 'Two']);
      const top = await topOf('One b');
      assert.ok(top >= 0 && top < 60, `at the top: ${top}`);
      await v.page.keyboard.type('New ');
      await calm(v);
      assert.deepEqual(await outline(v), ['One', '>One a', '>New One b*', 'Two', 'Two'], 'typed text');
      await v.page.evaluate(() => document.querySelector('.docx-edit').scrollTo(0, 0));
      await v.after(300);
      assert.deepEqual(await outline(v), ['One*', '>One a', '>New One b', 'Two', 'Two'], 'scrolling marks the heading');
      // Keys as in a tree.
      await v.page.focus('.docx-outline .pdf-outline-link');
      await press(v, 'ArrowLeft');
      await v.after(200);
      assert.deepEqual(await outline(v), ['One*', 'Two', 'Two'], 'folded');
      await press(v, 'ArrowDown');
      await press(v, 'Enter');
      await v.after(300);
      assert.deepEqual(await outline(v), ['One', 'Two*', 'Two']);
      assert.equal(await v.page.evaluate(() => document.activeElement.className), 'docx-part', 'the text has the focus');
      await press(v, 'Control+Alt+0');
      await calm(v);
      await v.page.keyboard.type('x');
      await same(v, host);
      assert.equal(host.refused.length, 0);
      await v.page.click('.docx-outline-btn');
      assert.equal(await v.page.$eval('.docx-outline', (el) => el.hidden), true);
      await v.page.click('.docx-outline-btn');
      await v.reload();
      await calm(v);
      assert.equal(await v.page.$eval('.docx-outline', (el) => el.hidden), false, 'the panel stays open for this file');
    });
  });

  test('letters typed while a dialog opens go into the dialog, not over the selected text', async (h) => {
    const build = () => X.makeDocx({ body: p(t('Alpha beta gamma')) + p(t('Second line')), sect: '<w:sectPr><w:headerReference w:type="default" r:id="rIdHead"/></w:sectPr>' });
    await edit(h, build, { slow: 400 }, async (v, host) => {
      await caret(v, 'beta', { all: true });
      await v.page.keyboard.type('x'); // (sent before the question of the dialog: it has to wait)
      await press(v, 'Control+k');
      await v.page.keyboard.type('www.a.exq');
      await press(v, 'Backspace');
      await v.page.waitForSelector('.docx-dialog');
      assert.equal(await v.page.$eval('.docx-dialog input', (el) => el.value), 'www.a.ex');
      await v.page.keyboard.type('ample');
      await press(v, 'Enter');
      await v.after(1500);
      await calm(v);
      assert.match(await xml(host), /Alpha x/);
      assert.equal((await lines(v))[0], 'Alpha xhttps://www.a.example gamma');
      // No dialog comes: the letters stand in the text.
      await caret(v, 'Header, page');
      await press(v, 'Control+Alt+f');
      await v.page.keyboard.type('!');
      await v.after(1500);
      await calm(v);
      assert.match(await xml(host, 'word/header1.xml'), />!Header, page </);
    });
  });

  test('keys for a dialog that is not open yet: Tab, Enter, Escape and an input method do nothing to the text', async (h) => {
    const build = () => X.makeDocx({ body: p(t('Alpha beta gamma')) + p(t('Second line')), sect: '<w:sectPr><w:headerReference w:type="default" r:id="rIdHead"/></w:sectPr>' });
    await edit(h, build, { slow: 300 }, async (v, host) => {
      const cdp = await v.page.createCDPSession();
      const field = (n = 0) => v.page.$$eval('.docx-dialog .fv-field', (all, n) => all[n].value, n);
      // Escape: no dialog comes, and the next letters are for the text again.
      await caret(v, 'Second', { all: true });
      await press(v, 'Control+k');
      await v.page.keyboard.type('www');
      await press(v, 'Escape');
      await v.after(1000);
      assert.equal(await v.page.$('.docx-dialog'), null);
      await v.page.keyboard.type('2nd');
      await calm(v);
      await v.after(700);
      assert.deepEqual(await lines(v), ['Alpha beta gamma', '2nd line']);
      // Tab goes to the next field and Enter is OK; what comes then is text.
      await caret(v, 'beta', { all: true });
      await press(v, 'Control+k');
      await v.page.keyboard.type('www.a.example');
      await press(v, 'Tab');
      await v.page.keyboard.type('word');
      await press(v, 'Enter');
      await v.page.keyboard.type('!');
      await v.after(2000);
      await calm(v);
      assert.equal(await v.page.$('.docx-dialog'), null);
      assert.deepEqual(await lines(v), ['Alpha word! gamma', '2nd line']);
      assert.match(await xml(host), /<w:hyperlink .*word.*<\/w:hyperlink>/);
      // Tab alone keeps what stands in the fields.
      await caret(v, 'word', { all: true });
      await press(v, 'Control+k');
      await press(v, 'Tab');
      await v.page.waitForSelector('.docx-dialog');
      assert.equal(await field(), 'https://www.a.example');
      await press(v, 'Escape');
      // Enter in a field of several lines is a line.
      await caret(v, 'line', { end: true });
      await v.page.keyboard.type('s'); // (the dialog waits until it is sent)
      await caret(v, 'gamma', { all: true });
      await press(v, 'Control+Alt+m');
      await v.page.keyboard.type('a');
      await press(v, 'Enter');
      await v.page.keyboard.type('b');
      await press(v, 'Control+Enter');
      await v.page.waitForSelector('.docx-dialog');
      assert.equal(await field(), 'a\nb');
      await press(v, 'Escape');
      // An input method: its letters go into the dialog too.
      await caret(v, 'gamma', { all: true });
      await press(v, 'Control+k');
      for (const text of ['に', 'にほ']) await cdp.send('Input.imeSetComposition', { text, selectionStart: text.length, selectionEnd: text.length });
      await v.after(900);
      assert.equal(await v.page.$('.docx-dialog'), null, 'it waits for the input method');
      await cdp.send('Input.insertText', { text: '日本' });
      await v.page.waitForSelector('.docx-dialog');
      assert.equal(await field(), '日本');
      await press(v, 'Escape');
      await calm(v);
      assert.deepEqual(await lines(v), ['Alpha word! gamma', '2nd lines']);
      // No dialog comes: everything stands in the text.
      await caret(v, 'Header, page');
      await press(v, 'Control+Alt+f');
      await v.page.keyboard.type('a');
      await press(v, 'Enter');
      await v.page.keyboard.type('b');
      await v.after(2000);
      await calm(v);
      assert.match(await xml(host, 'word/header1.xml'), />a<.*>bHeader, page </s);
      assert.deepEqual(host.refused, []);
    });
  });

  test('table styles: a header row with white bold text on a colour; bold off and typing in it', async (h) => {
    const styles = `${X.HEAD}<w:styles ${X.NS}><w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/></w:style><w:style w:type="table" w:styleId="S"><w:name w:val="S"/><w:tblStylePr w:type="firstRow"><w:rPr><w:b/><w:color w:val="FFFFFF"/></w:rPr><w:tcPr><w:shd w:val="clear" w:color="auto" w:fill="4472C4"/></w:tcPr></w:tblStylePr><w:tblStylePr w:type="band1Horz"><w:tcPr><w:shd w:val="clear" w:color="auto" w:fill="D9E2F3"/></w:tcPr></w:tblStylePr></w:style></w:styles>`;
    const build = () => X.makeDocx({ parts: { 'word/styles.xml': styles }, body: table([cell(p(t('Head'))), cell(p(t('Body')))], 1).replace('TableGrid', 'S').replace('</w:tblPr>', '<w:tblLook w:val="0420"/></w:tblPr>') + p(t('after')) });
    for (const theme of ['light', 'dark']) {
      await edit(h, build, { theme }, async (v, host) => {
        const look = (text) =>
          v.page.evaluate((text) => {
            const el = [...document.querySelectorAll('.docx-edit-page [data-n]')].find((x) => x.textContent === text);
            const css = getComputedStyle(el.querySelector('span') ?? el);
            return [css.color, css.fontWeight, getComputedStyle(el.closest('td')).backgroundColor];
          }, text);
        assert.deepEqual(await look('Head'), ['rgb(255, 255, 255)', '700', 'rgb(68, 114, 196)']);
        assert.deepEqual(await look('Body'), ['rgb(0, 0, 0)', '400', 'rgb(217, 226, 243)']);
        await caret(v, 'Head', { all: true });
        await v.after(300);
        assert.equal(await v.page.$eval('.docx-tools [aria-label^="Bold"]', (el) => el.getAttribute('aria-pressed')), 'true');
        await press(v, 'Control+b');
        await calm(v);
        assert.equal((await look('Head'))[1], '400');
        await caret(v, 'Head', { end: true });
        await v.page.keyboard.type('er');
        await calm(v);
        assert.match(await xml(host), /<w:b w:val="0"\/>.*Header</s);
      });
    }
  });

  test('a copied table with white text from its table style is pasted with text that can be seen', async (h) => {
    const styles = `${X.HEAD}<w:styles ${X.NS}><w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/></w:style><w:style w:type="table" w:styleId="S"><w:name w:val="S"/><w:tblStylePr w:type="firstRow"><w:rPr><w:color w:val="FFFFFF"/></w:rPr><w:tcPr><w:shd w:val="clear" w:color="auto" w:fill="4472C4"/></w:tcPr></w:tblStylePr></w:style></w:styles>`;
    const grid = table([cell(p(t('Head'))) + cell(p(t('own', '<w:color w:val="FF0000"/>')))], 2).replace('TableGrid', 'S').replace('</w:tblPr>', '<w:tblLook w:val="0420"/></w:tblPr>');
    await edit(h, () => X.makeDocx({ parts: { 'word/styles.xml': styles }, body: p(t('start')) + grid + p(t('end')) }), {}, async (v, host) => {
      await caret(v, 'start', { to: 'end' });
      const all = await v.page.evaluate(() => {
        const dt = new DataTransfer();
        document.activeElement.dispatchEvent(new ClipboardEvent('copy', { clipboardData: dt, bubbles: true, cancelable: true }));
        return Object.fromEntries(['text/plain', 'text/html'].map((x) => [x, dt.getData(x)]));
      });
      await caret(v, 'end', { end: true });
      await paste(v, all);
      await calm(v);
      const { cells } = pasteOp(host).blocks.find((b) => b.rows).rows[0];
      assert.deepEqual(cells.map((c) => c.paras[0].runs[0].format?.color), [undefined, 'FF0000']);
    });
  });

  test('outline: a letter typed in a heading changes its line only, and what is folded stays folded', async (h) => {
    await h.use(docxEditHost('letter.docx', HEADINGS), { width: 1000, height: 600 }, async (v) => {
      await v.page.click('.docx-mode-btn[data-mode="edit"]');
      await v.page.waitForSelector(EDITOR);
      await v.page.click('.docx-outline-btn');
      await calm(v);
      await v.page.click('.docx-outline .pdf-outline-toggle');
      await v.page.evaluate(() => (document.querySelector('.docx-outline .pdf-outline-list').dataset.same = '1'));
      await caret(v, 'One');
      await v.page.keyboard.type('New ');
      await calm(v);
      const look = () => v.page.$eval('.docx-outline .pdf-outline-toggle', (el) => [el.getAttribute('aria-label'), document.querySelectorAll('.docx-outline [data-same]').length]);
      assert.deepEqual([await outline(v), await look()], [['New One*', 'Two', 'Two'], ['Expand New One', 1]]);
      await v.page.click('.docx-outline .pdf-outline-toggle');
      assert.deepEqual([(await outline(v)).length, (await look())[0]], [5, 'Collapse New One']);
    });
  });

  test('outline: in a narrow panel it lies over the page and closes; a document without headings says so', async (h) => {
    await h.use(docxEditHost('letter.docx', THREE), { width: 340, height: 600 }, async (v) => {
      assert.equal(await v.page.evaluate(() => document.querySelector('.docx-bar').scrollWidth <= innerWidth), true);
      await v.page.click('.docx-outline-btn');
      assert.match(await v.page.$eval('.docx-outline', (el) => el.textContent), /no headings/);
      await press(v, 'Escape');
      assert.equal(await v.page.$eval('.docx-outline', (el) => el.hidden), true);
      await v.page.click('.docx-outline-btn');
      await v.page.mouse.click(330, 400);
      assert.equal(await v.page.$eval('.docx-outline', (el) => el.hidden), true);
    });
  });

  test('the Preview stays the first view; Edit starts the engine, the arrow keys and the focus follow', async (h) => {
    const host = docxEditHost('letter.docx', EVERYTHING);
    await h.use(host, {}, async (v) => {
      assert.equal(await v.page.$(EDITOR), null);
      assert.equal(host.engine, undefined, 'nothing is parsed for editing before the user asks');
      await v.page.focus('.docx-mode-btn[data-mode="preview"]');
      await v.page.keyboard.press('ArrowRight');
      await v.page.waitForSelector(EDITOR);
      assert.equal(await v.page.$eval('.docx-mode-btn[data-mode="edit"]', (b) => b.getAttribute('aria-checked')), 'true');
      await same(v, host);
      await v.page.click('.docx-mode-btn[data-mode="preview"]');
      await v.settle();
      assert.equal(await v.page.$eval('.docx-tools', (el) => el.hidden), true);
      await v.reload();
      assert.equal(await v.page.$eval('.docx-mode-btn[data-mode="preview"]', (b) => b.getAttribute('aria-checked')), 'true');
    });
  });

  test('typing, Enter, Shift+Enter, joining and deleting change the document, and undo brings each step back', async (h) => {
    await edit(h, THREE, {}, async (v, host) => {
      await caret(v, 'beta', { end: true });
      await v.page.keyboard.type(' and more');
      await calm(v);
      assert.deepEqual(await lines(v), ['Alpha beta and more gamma', 'Second line', 'Third']);
      assert.equal(host.ops.length, 1, 'one run of typing is one step');
      await v.page.keyboard.press('Enter');
      await v.page.keyboard.type('New');
      await calm(v);
      assert.deepEqual(await lines(v), ['Alpha beta and more', 'New gamma', 'Second line', 'Third']);
      assert.equal(await before$(v), 'New');
      await press(v, 'Shift+Enter');
      await v.page.keyboard.type('x');
      await calm(v);
      assert.match(await xml(host), /New<\/w:t><w:br\/>|New<\/w:t><\/w:r><w:r><w:br\/>/);
      await same(v, host);
      await press(v, 'Backspace');
      await press(v, 'Backspace');
      await press(v, 'Home');
      await press(v, 'Backspace');
      await calm(v);
      assert.deepEqual(await lines(v), ['Alpha beta and moreNew gamma', 'Second line', 'Third']);
      await press(v, 'End');
      await press(v, 'Delete');
      await calm(v);
      assert.deepEqual(await lines(v), ['Alpha beta and moreNew gammaSecond line', 'Third']);
      await press(v, 'Control+Backspace');
      await calm(v);
      assert.deepEqual(await lines(v), ['Alpha beta and moreNew Second line', 'Third'].map((s, i) => (i ? s : s.replace('New Second', 'New Second'))));
      for (let i = host.done.length; i; i--) await press(v, 'Control+z');
      await calm(v);
      assert.deepEqual(await lines(v), ['Alpha beta gamma', 'Second line', 'Third']);
      for (let i = host.undone.length; i; i--) await press(v, 'Control+y');
      await calm(v);
      assert.deepEqual(await lines(v), ['Alpha beta and moreNew Second line', 'Third']);
      assert.deepEqual(host.refused, []);
    });
  });

  test('fast typing over a slow host: every letter arrives once and in order, through Enter and formats', async (h) => {
    await edit(h, THREE, { slow: 120 }, async (v, host) => {
      await caret(v, 'Third', { end: true });
      await v.page.keyboard.type(' one two');
      await v.page.keyboard.press('Enter');
      await v.page.keyboard.type('three ');
      await press(v, 'Control+b');
      await v.page.keyboard.type('four');
      await press(v, 'Control+b');
      await v.page.keyboard.type(' five');
      await v.page.keyboard.press('Enter');
      await v.page.keyboard.type('six');
      await v.page.keyboard.press('Backspace');
      await H.becomes(() => lines(v), ['Alpha beta gamma', 'Second line', 'Third one two', 'three four five', 'si']);
      await calm(v);
      await v.after(1500);
      assert.match(await xml(host), /<w:b\/>[^]{0,80}<w:t[^>]*>four<\/w:t>/);
      assert.deepEqual(host.refused, []);
    });
  });

  test('text typed right after Ctrl+Z is kept, also when the host is slow', async (h) => {
    await edit(h, THREE, { slow: 100 }, async (v, host) => {
      await caret(v, 'Third', { end: true });
      await v.page.keyboard.type(' one');
      await press(v, 'Control+z');
      await v.page.keyboard.type(' two');
      await press(v, 'Control+z');
      await press(v, 'Control+z'); // nothing left to undo
      await v.page.keyboard.type(' three');
      await H.becomes(async () => (await lines(v)).pop(), 'Third three');
      await calm(v);
      assert.deepEqual(host.refused, []);
    });
  });

  test('Ctrl+S sends the typed text first; the host can ask for it too (flushRequest)', async (h) => {
    await edit(h, THREE, {}, async (v, host) => {
      await caret(v, 'Third', { end: true });
      await v.page.keyboard.type('!');
      await press(v, 'Control+s');
      await H.becomes(async () => host.commands, ['save']);
      assert.equal(last(host)?.text, '!');
      await v.page.keyboard.type('?');
      await v.push({ type: 'flushRequest', id: 5 });
      await H.becomes(async () => host.flushed, [5]);
      assert.equal(last(host)?.text, '?');
    });
  });

  test('an input method (Tamil, Japanese), emoji and a surrogate pair', async (h) => {
    await edit(h, THREE, {}, async (v, host) => {
      const cdp = await v.page.createCDPSession();
      const compose = async (steps, done) => {
        for (const text of steps) await cdp.send('Input.imeSetComposition', { text, selectionStart: text.length, selectionEnd: text.length });
        await cdp.send('Input.insertText', { text: done });
      };
      await caret(v, 'Second', { end: true });
      await compose(['த', 'தமி', 'தமிழ்'], 'தமிழ்');
      await calm(v);
      assert.deepEqual(await lines(v), ['Alpha beta gamma', 'Secondதமிழ் line', 'Third']);
      assert.equal(await before$(v), 'Secondதமிழ்');
      await compose(['に', 'にほ', '日本'], '日本');
      await v.page.keyboard.type('a');
      await cdp.send('Input.insertText', { text: '🎉' });
      await calm(v);
      assert.deepEqual((await lines(v))[1], 'Secondதமிழ்日本a🎉 line');
      await press(v, 'Backspace');
      await calm(v);
      assert.deepEqual((await lines(v))[1], 'Secondதமிழ்日本a line');
      // Over a selection, and at the start of an empty paragraph.
      await caret(v, 'Alpha', { all: true });
      await compose(['かな'], '仮名');
      await calm(v);
      assert.equal((await lines(v))[0], '仮名 beta gamma');
      await press(v, 'End');
      await press(v, 'Enter');
      await calm(v);
      await compose(['வ', 'வண'], 'வணக்கம்');
      await calm(v);
      assert.equal((await lines(v))[1], 'வணக்கம்');
      // Left without a result: nothing stays.
      await cdp.send('Input.imeSetComposition', { text: 'zz', selectionStart: 2, selectionEnd: 2 });
      await cdp.send('Input.imeSetComposition', { text: '', selectionStart: 0, selectionEnd: 0 });
      await calm(v);
      assert.equal((await lines(v))[1], 'வணக்கம்');
      assert.deepEqual(host.refused, []);
    });
  });

  test('an input method with Track changes: at the caret, over a selection and behind deleted text', async (h) => {
    await edit(h, THREE, { slow: 40 }, async (v, host) => {
      const cdp = await v.page.createCDPSession();
      const compose = async (steps, done) => {
        for (const text of steps) await cdp.send('Input.imeSetComposition', { text, selectionStart: text.length, selectionEnd: text.length });
        await cdp.send('Input.insertText', { text: done });
      };
      await caret(v, 'Alpha', { end: true });
      await press(v, 'Control+Shift+e');
      await calm(v);
      await compose(['த', 'தமி'], 'தமிழ்');
      await compose(['க'], 'கா');
      await press(v, 'Backspace');
      await calm(v);
      assert.equal((await lines(v))[0], 'Alphaதமிழ்க beta gamma');
      await caret(v, 'beta', { all: true });
      await compose(['に', 'にほ'], '日本');
      await compose(['ご'], '語');
      await calm(v);
      assert.equal((await lines(v))[0], 'Alphaதமிழ்க 日本語beta gamma');
      assert.equal(await before$(v), 'Alphaதமிழ்க 日本語');
      const now = await xml(host);
      assert.match(now, /<w:ins [^>]*><w:r><w:t>தமிழ்க<\/w:t><\/w:r><\/w:ins>/);
      assert.match(now, /<w:ins [^>]*><w:r><w:t>日本語<\/w:t><\/w:r><\/w:ins><w:del [^>]*><w:r><w:delText>beta<\/w:delText>/);
      assert.deepEqual(host.refused, []);
    });
  });

  test('an input method that starts the next letter at once (Korean), also while the host is slow', async (h) => {
    await edit(h, THREE, { slow: 60 }, async (v, host) => {
      const cdp = await v.page.createCDPSession();
      const syllables = (list) =>
        Promise.all(
          list.flatMap(([steps, done]) => [
            ...steps.map((text) => cdp.send('Input.imeSetComposition', { text, selectionStart: text.length, selectionEnd: text.length })),
            cdp.send('Input.insertText', { text: done }),
          ]),
        );
      await caret(v, 'Second', { end: true });
      for (let round = 0; round < 4; round++) {
        await press(v, 'Enter');
        await syllables([[['ㅎ', '하'], '한'], [['ㄱ', '그'], '글'], [['ㅇ', '이'], '입']]);
        await v.page.keyboard.type('.');
      }
      await calm(v);
      assert.deepEqual(await lines(v), ['Alpha beta gamma', 'Second', '한글입.', '한글입.', '한글입.', '한글입. line', 'Third']);
      assert.deepEqual(host.engine.model().parts[0].blocks.map((b) => b.html.replace(/<[^>]*>/g, '')), await lines(v));
      assert.deepEqual(host.refused, []);
    });
  });

  test('Ctrl+Backspace and Ctrl+Delete take a word, also behind an action the host has not answered', async (h) => {
    await edit(h, THREE, { slow: 100 }, async (v, host) => {
      await caret(v, 'Alpha beta', { end: true });
      await press(v, 'Enter');
      await v.page.keyboard.type('one two');
      await press(v, 'Control+Backspace');
      await press(v, 'Control+Delete');
      await calm(v);
      assert.deepEqual(await lines(v), ['Alpha beta', 'one gamma', 'Second line', 'Third']);
      await press(v, 'Control+Backspace');
      await calm(v);
      assert.deepEqual(await lines(v), ['Alpha beta', 'gamma', 'Second line', 'Third']);
      assert.deepEqual(host.refused, []);
    });
  });

  /** `keys`: Ctrl+Shift+V comes first. */
  const paste = (v, data, keys = false) =>
    v.page.evaluate(
      (data, keys) => {
        const dt = new DataTransfer();
        for (const [type, text] of Object.entries(data)) dt.setData(type, text);
        const to = document.activeElement;
        if (keys) to.dispatchEvent(new KeyboardEvent('keydown', { key: 'V', code: 'KeyV', ctrlKey: true, shiftKey: true, bubbles: true, cancelable: true }));
        to.dispatchEvent(new ClipboardEvent('paste', { clipboardData: dt, bubbles: true, cancelable: true }));
      },
      data,
      keys,
    );
  const pasteOp = (host) => host.ops.findLast((op) => op.kind === 'paste');

  test('paste from a web page: clean, with headings, lists, tables, links, emphasis and clear colours', async (h) => {
    await edit(h, THREE, {}, async (v, host) => {
      const asked = [];
      v.page.on('request', (r) => asked.push(r.url()));
      await caret(v, 'line', { end: true });
      await press(v, 'Enter');
      await calm(v);
      await paste(v, {
        'text/plain': 'x',
        'text/html': `<meta charset="utf-8"><style>p{color:red}</style><script>window.bad = 1</script>
          <h2 style="color: rgb(20, 20, 20); font-family: Arial; font-size: 30px">Head <b onclick="bad=1">line</b></h2>
          <p style="text-align:center">One   <strong>bold</strong> <em>slanted</em> <u>under</u>
            <span style="color: rgb(200, 0, 0); font-size: 8px">red</span> <a href="https://example.com/a?b=1">good</a> <a href="javascript:alert(1)">bad</a>
            <img src="https://example.com/spy.png" onerror="window.bad = 1"><svg onload="window.bad = 1"></svg> H<sub>2</sub>O</p>
          <ul><li>First</li><li><p>Second</p><ol><li>Inner</li></ol></li></ul>
          <table><tr><th>A</th><th>B</th></tr><tr><td colspan="2">wide</td></tr></table>
          <pre>a  b\n c</pre><br class="Apple-interchange-newline">`,
      });
      await calm(v);
      assert.deepEqual(host.refused, []);
      assert.deepEqual(pasteOp(host).blocks, [
        { runs: [{ text: 'Head ' }, { text: 'line', format: { bold: true } }], style: 'heading2' },
        {
          runs: [{ text: 'One ' }, { text: 'bold', format: { bold: true } }, { text: ' ' }, { text: 'slanted', format: { italic: true } }, { text: ' ' }, { text: 'under', format: { underline: true } }, { text: ' ' }, { text: 'red', format: { color: 'C80000' } }, { text: ' ' }, { text: 'good', url: 'https://example.com/a?b=1' }, { text: ' bad H' }, { text: '2', format: { vert: 'sub' } }, { text: 'O' }],
          align: 'center',
        },
        { runs: [{ text: 'First' }], list: { kind: 'bullet', level: 0, first: true } },
        { runs: [{ text: 'Second' }], list: { kind: 'bullet', level: 0 } },
        { runs: [{ text: 'Inner' }], list: { kind: 'number', level: 1 } },
        { rows: [{ cells: ['A', 'B'].map((text) => ({ paras: [{ runs: [{ text, format: { bold: true } }] }] })) }, { cells: [{ paras: [{ runs: [{ text: 'wide' }] }], cols: 2 }] }] },
        { runs: [{ text: 'a  b\v c' }] },
      ]);
      assert.deepEqual((await lines(v)).slice(0, 7), ['Alpha beta gamma', 'Second line', 'Head line', 'One bold slanted under red good bad H2O', 'First', 'Second', 'Inner']);
      assert.equal(await v.page.evaluate(() => window.bad), undefined);
      assert.deepEqual(asked, [], 'nothing is loaded');
      assert.match(await v.page.$eval('.docx-say, [role="status"]', (el) => el.closest('body').textContent), /without the pictures/);
      await v.page.keyboard.type('!');
      await calm(v);
      await press(v, 'Control+z');
      await press(v, 'Control+z');
      await calm(v);
      assert.deepEqual(await lines(v), ['Alpha beta gamma', 'Second line', '', 'Third']);
    });
  });

  test('paste from a web page: hidden text stays out; coloured code with too many pieces comes as text', async (h) => {
    await edit(h, THREE, {}, async (v, host) => {
      await caret(v, 'Third', { end: true });
      await paste(v, { 'text/plain': 'x', 'text/html': '<b>seen</b><i style="visibility:hidden">h1 <span style="visibility:visible">back</span></i><i style="font-size:0">h2<span style="font-size:12px"> big</span></i><i style="opacity:0">h3</i><i hidden>h4</i><i style="display:none">h5</i>' });
      await calm(v);
      assert.equal((await lines(v)).at(-1), 'Thirdseenback big');
      const code = Array.from({ length: 6000 }, (_, i) => `<span style="color:#c00000">k${i}</span> `).join('');
      await paste(v, { 'text/plain': ' the code', 'text/html': `<pre>${code}</pre>` });
      await calm(v);
      assert.equal((await lines(v)).at(-1), 'Thirdseenback big the code');
      // More values than the host takes in one edit.
      const many = `<p>${Array.from({ length: 24 }, (_, i) => `<b>b${i}</b> `).join('')}</p>`.repeat(1500);
      await paste(v, { 'text/plain': ' and more', 'text/html': many });
      await calm(v);
      assert.equal((await lines(v)).at(-1), 'Thirdseenback big the code and more');
      assert.deepEqual(host.refused, []);
    });
  });

  test('paste from Word: lists, title, colours, sizes and hidden parts; Ctrl+Shift+V gives the text only', async (h) => {
    await edit(h, THREE, {}, async (v, host) => {
      const item = (text, mark, level) =>
        `<p class=MsoListParagraph style='margin-left:.5in;mso-list:l0 level${level} lfo1'><![if !supportLists]><span style='font-family:Symbol;mso-list:Ignore'>${mark}<span style='font:7.0pt "Times New Roman"'>&nbsp;&nbsp;&nbsp;</span></span><![endif]>${text}<o:p></o:p></p>`;
      const html = `<html xmlns:o="urn:schemas-microsoft-com:office:office"><body><!--StartFragment--><p class=MsoTitle>Big<o:p></o:p></p>
        <p class=MsoNormal><span style='font-size:18.0pt;font-family:"Georgia",serif;color:#7030A0;background:yellow'>Purple\ntext</span><a style='mso-footnote-id:ftn1' href="#_ftn1"><span>[1]</span></a><o:p></o:p></p>
        <p class=MsoNormal><o:p>&nbsp;</o:p></p>${item('Dot', '·', 1)}${item('Inner', '1.', 2)}${item('Dot two', '·', 1)}
        <div style='mso-element:footnote-list'><p>The note</p></div><!--EndFragment--></body></html>`;
      await caret(v, 'Third', { end: true });
      await press(v, 'Enter');
      await calm(v);
      await paste(v, { 'text/plain': 'x', 'text/html': html });
      await calm(v);
      assert.deepEqual(pasteOp(host).blocks, [
        { runs: [{ text: 'Big' }], style: 'title' },
        { runs: [{ text: 'Purple text', format: { highlight: 'yellow', color: '7030A0', size: 18, font: 'Georgia' } }] },
        { runs: [] },
        { runs: [{ text: 'Dot' }], list: { kind: 'bullet', level: 0, first: true } },
        { runs: [{ text: 'Inner' }], list: { kind: 'number', level: 1 } },
        { runs: [{ text: 'Dot two' }], list: { kind: 'bullet', level: 0 } },
      ]);
      assert.deepEqual((await lines(v)).slice(3), ['Big', 'Purple text', '', 'Dot', 'Inner', 'Dot two']);
      const count = host.ops.filter((op) => op.kind === 'paste').length;
      await paste(v, { 'text/plain': ' plain', 'text/html': '<b>bold</b>' }, true);
      await calm(v);
      await paste(v, { 'text/plain': ' code', 'text/html': '<b>bold</b>', 'vscode-editor-data': '{}' });
      await calm(v);
      assert.equal((await lines(v)).at(-1), 'Dot two plain code');
      assert.equal(host.ops.filter((op) => op.kind === 'paste').length, count, 'text only');
      await paste(v, { 'text/plain': ' bold ', 'text/html': '<span> </span><b>bold</b> ' });
      await calm(v);
      assert.match(await xml(host), /<w:b\/><w:bCs\/><\/w:rPr><w:t[^>]*>bold/);
      assert.equal((await lines(v)).at(-1), 'Dot two plain code bold ', 'the spaces at both ends stay');
      assert.deepEqual(host.refused, []);
    });
  });

  test('copy and paste in the editor keeps formats, styles, lists and tables', async (h) => {
    const body = p(t('Head'), '<w:pStyle w:val="berschrift1"/>') + p(`${t('Two  ')}${t('bold words', '<w:b/>')}`) + li('Item', 1) + li('Inner', 1, 1) + p('') + table([cell(p(t('A1'))) + cell(p(t('B1')))], 2) + p(t('End'));
    await edit(h, () => X.makeDocx({ body }), {}, async (v, host) => {
      const copy = () =>
        v.page.evaluate(() => {
          const dt = new DataTransfer();
          document.activeElement.dispatchEvent(new ClipboardEvent('copy', { clipboardData: dt, bubbles: true, cancelable: true }));
          return Object.fromEntries(['text/plain', 'text/html'].map((x) => [x, dt.getData(x)]));
        });
      await caret(v, 'bold', { all: true });
      const word = await copy();
      await caret(v, 'End', { end: true });
      await paste(v, word);
      await calm(v);
      assert.deepEqual(pasteOp(host).blocks, [{ runs: [{ text: 'bold', format: { bold: true } }] }]);
      assert.equal((await lines(v)).at(-1), 'Endbold');
      await press(v, 'Control+a');
      const all = await copy();
      await caret(v, 'End', { end: true });
      await press(v, 'End');
      await press(v, 'Enter');
      await calm(v);
      await paste(v, all);
      await calm(v);
      const [head, two, item, inner, empty, grid, end] = pasteOp(host).blocks;
      assert.equal(head.style, 'heading1');
      assert.deepEqual(two.runs, [{ text: 'Two  ' }, { text: 'bold words', format: { bold: true } }]);
      assert.deepEqual([item.list, inner.list.level, empty.runs, grid.rows[0].cells.length], [{ kind: item.list.kind, level: 0, first: true }, 1, [], 2]);
      assert.equal(end.runs.map((r) => r.text).join(''), 'Endbold');
      const now = await lines(v);
      const half = now.length / 2;
      assert.deepEqual(now.slice(half), now.slice(0, half));
      assert.deepEqual(host.refused, []);
    });
  });

  test('fields: page number and date from the menu, Backspace selects and deletes; table of contents: insert, update, delete', async (h) => {
    const body = p(t('First line')) + p(t('Head one'), '<w:pStyle w:val="berschrift1"/>') + p(t('Some text'));
    await edit(h, () => X.makeDocx({ body }), {}, async (v, host) => {
      const insert = async (name) => {
        await tool(v, 'Insert');
        await item(v, name);
        await calm(v);
      };
      await caret(v, 'Some text', { end: true });
      await insert('Page number');
      await v.page.keyboard.type(' of ');
      await insert('Number of pages');
      await insert('Today’s date');
      assert.equal((await lines(v)).at(-1), `Some text1 of 1${await v.page.$eval(`${EDITOR} [data-n]:last-child [data-simple]:last-child`, (el) => el.textContent)}`);
      assert.match(await xml(host), / PAGE .* NUMPAGES .* DATE /);
      await press(v, 'Backspace');
      await calm(v);
      assert.match(await status(v), /Press the key again to delete the field/);
      assert.match(await xml(host), / DATE /);
      await press(v, 'Backspace');
      await calm(v);
      assert.doesNotMatch(await xml(host), / DATE /);
      await caret(v, 'First', {});
      await insert('Table of contents');
      assert.deepEqual(await lines(v), ['Contents', 'Head one\t', '', 'First line', 'Head one', 'Some text1 of 1']);
      await caret(v, 'Some text', {});

      await insert('Update table of contents');
      assert.match(await status(v), /current headings/);
      await insert('Delete table of contents');
      assert.deepEqual(await lines(v), ['First line', 'Head one', 'Some text1 of 1']);
      await press(v, 'Control+z');
      await calm(v);
      assert.equal((await lines(v))[0], 'Contents');
      assert.deepEqual(host.refused, []);
    });
  });

  test('paste of the text only: tabs, lines and no HTML; cut and copy give the text', async (h) => {
    await edit(h, THREE, {}, async (v, host) => {
      await caret(v, 'beta', { all: true });
      await paste(v, { 'text/plain': 'one\ttwo\r\nthree & <four>', 'text/html': '<b onclick="x">HTML</b><img src=x onerror=alert(1)>' }, true);
      await calm(v);
      assert.deepEqual(await lines(v), ['Alpha one\ttwo', 'three & <four> gamma', 'Second line', 'Third']);
      assert.match(await xml(host), /<w:tab\/>/);
      await caret(v, 'three', { all: true });
      const cut = await v.page.evaluate(() => {
        const dt = new DataTransfer();
        document.activeElement.dispatchEvent(new ClipboardEvent('cut', { clipboardData: dt, bubbles: true, cancelable: true }));
        return dt.getData('text/plain');
      });
      assert.equal(cut, 'three');
      await calm(v);
      assert.equal((await lines(v))[1], ' & <four> gamma');
      assert.deepEqual(host.refused, []);
    });
  });

  test('bold, italic, underline, strike, colour, highlight, size, font and clear: on a selection and for the next text', async (h) => {
    await edit(h, THREE, {}, async (v, host) => {
      await caret(v, 'beta', { all: true });
      for (const key of ['Control+b', 'Control+i', 'Control+u']) await press(v, key);
      await calm(v);
      await tool(v, 'Strikethrough');
      await calm(v);
      assert.match(await xml(host), /<w:rPr><w:b\/>.*<w:i\/>.*<w:strike\/>.*<w:u w:val="single"\/><\/w:rPr><w:t[^>]*>beta/);
      assert.equal(await v.page.evaluate(() => getSelection().toString()), 'beta', 'the selection stays');
      assert.equal(await v.page.$eval('.docx-tools [aria-label^="Bold"]', (b) => b.getAttribute('aria-pressed')), 'true');
      await tool(v, 'Font colour');
      await v.page.click('.fv-menu [aria-label="Red"], .fv-menu [title="Red"]');
      await calm(v);
      await tool(v, 'Highlight');
      await item(v, 'Yellow').catch(() => v.page.click('.fv-menu [title="Yellow"]'));
      await calm(v);
      await tool(v, 'Font size');
      await item(v, '20');
      await calm(v);
      await tool(v, 'Font:');
      await item(v, 'Georgia');
      await calm(v);
      const run = /<w:rPr>((?:(?!<\/w:rPr>).)*)<\/w:rPr><w:t[^>]*>beta/.exec(await xml(host))[1];
      for (const want of ['w:ascii="Georgia"', '<w:color w:val="FF0000"/>', '<w:sz w:val="40"/>', '<w:highlight w:val="yellow"/>']) assert.ok(run.includes(want), `${want} in ${run}`);
      await same(v, host);
      await press(v, 'Control+Space');
      await calm(v);
      assert.match(await xml(host), /<w:r><w:t[^>]*>Alpha beta gamma|<w:r><w:t[^>]*>beta/);
      // No selection: the next text gets it.
      await caret(v, 'Third', { end: true });
      await press(v, 'Control+b');
      await v.page.keyboard.type('bold');
      await calm(v);
      assert.match(await xml(host), /<w:b\/>(?:<w:bCs\/>)?<\/w:rPr><w:t[^>]*>bold/);
      assert.deepEqual(host.refused, []);
    });
  });

  test('paragraph styles, alignment, indent, spacing and lists', async (h) => {
    await edit(h, THREE, {}, async (v, host) => {
      await caret(v, 'Alpha');
      await press(v, 'Control+Alt+1');
      await calm(v);
      assert.equal(await v.page.$eval(`${EDITOR} > :first-child`, (el) => el.localName), 'h1');
      assert.equal(await before$(v), '');
      await tool(v, 'Paragraph style');
      await item(v, 'Heading 2');
      await calm(v);
      assert.equal(await v.page.$eval(`${EDITOR} > :first-child`, (el) => el.localName), 'h2');
      await tool(v, 'Alignment');
      await item(v, 'Centre');
      await calm(v);
      assert.match(await xml(host), /<w:jc w:val="center"\/>/);
      await caret(v, 'Second', { to: 'Third' });
      await tool(v, 'Numbers');
      await calm(v);
      assert.deepEqual(await v.page.$$eval(`${EDITOR} .docx-li`, (all) => all.map((el) => el.dataset.label)), ['1.', '2.']);
      await caret(v, 'Third');
      await press(v, 'Tab');
      await calm(v);
      assert.deepEqual(await v.page.$$eval(`${EDITOR} .docx-li`, (all) => all.map((el) => el.dataset.level)), ['0', '1']);
      const left = await v.page.$$eval(`${EDITOR} .docx-li`, (all) => all.map((el) => el.getBoundingClientRect().left));
      assert.ok(left[1] > left[0] + 10, `the second level is indented: ${left}`);
      await press(v, 'Shift+Tab');
      await press(v, 'End');
      await press(v, 'Enter');
      await press(v, 'Enter');
      await v.page.keyboard.type('after');
      await calm(v);
      assert.equal(await v.page.$$eval(`${EDITOR} .docx-li`, (all) => all.length), 2, 'Enter in an empty item ends the list');
      assert.equal((await lines(v)).pop(), 'after');
      await tool(v, 'More indent');
      await calm(v);
      assert.match(await xml(host), /<w:ind w:left="720"\/>/);
      await tool(v, 'Spacing');
      await item(v, '1.5');
      await calm(v);
      assert.match(await xml(host), /<w:spacing [^>]*w:line="360"/);
      assert.deepEqual(host.refused, []);
    });
  });

  test('find and replace: count, next, one, all; undo of all is one step', async (h) => {
    await edit(h, () => X.makeDocx({ body: p(t('the ca') + t('t and the Cat')) + p(t('cat')) }), {}, async (v, host) => {
      await caret(v, 'the');
      await press(v, 'Control+h');
      await v.page.keyboard.type('cat');
      await H.becomes(() => v.page.$eval('.docx-find .fv-find-count', (el) => el.textContent), '1 of 3');
      await v.page.keyboard.press('Enter');
      await H.becomes(() => v.page.$eval('.docx-find .fv-find-count', (el) => el.textContent), '2 of 3');
      await press(v, 'Shift+Enter');
      await H.becomes(() => v.page.$eval('.docx-find .fv-find-count', (el) => el.textContent), '1 of 3');
      await v.page.focus('.docx-find .fv-find-replace input');
      await v.page.keyboard.type('dog');
      await v.page.evaluate(() => [...document.querySelectorAll('.docx-find button')].find((b) => b.textContent === 'Replace').click());
      await H.becomes(() => lines(v), ['the dog and the Cat', 'cat']);
      await v.page.evaluate(() => [...document.querySelectorAll('.docx-find button')].find((b) => b.textContent === 'Replace all').click());
      await H.becomes(() => lines(v), ['the dog and the dog', 'dog']);
      await v.page.keyboard.press('Escape');
      await H.becomes(() => v.page.$eval('.docx-find', (el) => el.hidden), true);
      await press(v, 'Control+z');
      await H.becomes(() => lines(v), ['the dog and the Cat', 'cat']);
      assert.deepEqual(host.refused, []);
    });
  });

  test('tables: insert, type and Tab through, rows, columns, delete', async (h) => {
    await edit(h, THREE, {}, async (v, host) => {
      await caret(v, 'Alpha', { end: true });
      await tool(v, 'Insert');
      await item(v, 'Table');
      await v.page.waitForSelector('.docx-dialog');
      await v.page.keyboard.type('2');
      await v.page.keyboard.press('Tab');
      await v.page.keyboard.type('2');
      await v.page.keyboard.press('Enter');
      await v.page.waitForSelector(`${EDITOR} table`);
      await calm(v);
      const size = () => v.page.$eval(`${EDITOR} table`, (el) => [el.rows.length, el.rows[0].cells.length]);
      assert.deepEqual(await size(), [2, 2]);
      await v.page.keyboard.type('a');
      await press(v, 'Tab');
      await v.page.keyboard.type('cell b');
      await press(v, 'Tab');
      await v.page.keyboard.type('c');
      await press(v, 'Tab');
      await press(v, 'Tab'); // past the last cell: a new row
      await v.page.keyboard.type('d');
      await calm(v);
      assert.deepEqual(await size(), [3, 2]);
      assert.deepEqual(await v.page.$$eval(`${EDITOR} td`, (all) => all.map((el) => el.textContent)), ['a', 'cell b', 'c', '', 'd', '']);
      await tool(v, 'Table');
      await item(v, 'Insert column right');
      await calm(v);
      assert.deepEqual(await size(), [3, 3]);
      await tool(v, 'Table');
      await item(v, 'Delete row');
      await calm(v);
      assert.deepEqual(await size(), [2, 3]);
      await same(v, host);
      await caret(v, 'cell b');
      await tool(v, 'Table');
      await item(v, 'Delete table');
      await calm(v);
      assert.equal(await v.page.$(`${EDITOR} table`), null);
      await press(v, 'Control+z');
      await calm(v);
      assert.deepEqual(await size(), [2, 3]);
      assert.deepEqual(host.refused, []);
    });
  });

  test('pictures: insert from a file, resize with a grip, description, replace, delete', async (h) => {
    await edit(h, THREE, {}, async (v, host) => {
      await caret(v, 'Second', { end: true });
      const file = require('path').join(require('os').tmpdir(), `fs-docx-${process.pid}.png`);
      require('fs').writeFileSync(file, Buffer.from((await v.page.evaluate(() => Object.assign(document.createElement('canvas'), { width: 120, height: 60 }).toDataURL())).split(',')[1], 'base64'));
      try {
        const pick = async (open) => {
          const [chooser] = await Promise.all([v.page.waitForFileChooser(), open()]);
          await chooser.accept([file]);
          await v.settle();
          await calm(v);
        };
        await pick(async () => {
          await tool(v, 'Insert');
          await item(v, 'Picture');
        });
        await v.page.waitForFunction((sel) => document.querySelector(`${sel} img`)?.naturalWidth > 0, {}, EDITOR);
        await v.page.click(`${EDITOR} img`);
        await v.page.waitForSelector('.docx-pic-se');
        const box = await v.page.$eval('.docx-pic-se', (el) => el.getBoundingClientRect().toJSON());
        const was = await v.page.$eval(`${EDITOR} img`, (el) => el.getBoundingClientRect().width);
        await v.page.mouse.move(box.x + 4, box.y + 4);
        await v.page.mouse.down();
        await v.page.mouse.move(box.x + 44, box.y + 24, { steps: 4 });
        await v.page.mouse.up();
        await calm(v);
        const now = await v.page.$eval(`${EDITOR} img`, (el) => el.getBoundingClientRect().width);
        assert.ok(now > was + 20, `${was} -> ${now}`);
        assert.equal(host.ops.filter((o) => o.kind === 'pictureSet').length, 1, 'one drag is one step');
        await v.page.keyboard.press('Enter');
        await v.page.waitForSelector('.docx-dialog input');
        await v.page.keyboard.type('A red bar');
        await v.page.keyboard.press('Enter');
        await calm(v);
        assert.match(await xml(host), /descr="A red bar"/);
        await pick(() => tool(v, 'Replace the picture'));
        await v.page.click(`${EDITOR} img`);
        await v.page.keyboard.press('Delete');
        await calm(v);
        assert.equal(await v.page.$(`${EDITOR} img`), null);
        await press(v, 'Control+z');
        await calm(v);
        assert.equal(await v.page.$$eval(`${EDITOR} img`, (l) => l.length), 1);
      } finally {
        require('fs').rmSync(file, { force: true });
      }
      assert.deepEqual(host.refused, []);
    });
  });

  test('links: insert, open with Ctrl+click, change, remove; a dangerous address is refused', async (h) => {
    await edit(h, THREE, {}, async (v, host) => {
      await caret(v, 'beta', { all: true });
      await press(v, 'Control+k');
      await v.page.waitForSelector('.docx-dialog input');
      await v.page.keyboard.type('javascript:alert(1)');
      await v.page.keyboard.press('Enter');
      await calm(v);
      assert.ok(await v.page.$('.docx-dialog'), 'the dialog stays and says why');
      assert.equal(host.ops.length, 0);
      await press(v, 'Control+a');
      await v.page.keyboard.type('https://example.com/a?b=1&c=2');
      await v.page.keyboard.press('Enter');
      await calm(v);
      const link = `${EDITOR} a`;
      assert.equal(await v.page.$eval(link, (a) => a.textContent), 'beta');
      assert.match(await xml(host, 'word/_rels/document.xml.rels'), /https:\/\/example\.com\/a\?b=1&amp;c=2/);
      await v.page.keyboard.down('Control');
      await v.page.click(link);
      await v.page.keyboard.up('Control');
      await H.becomes(async () => host.links, ['https://example.com/a?b=1&c=2']);
      assert.deepEqual(host.refused, []);
    });
  });

  test('a link on a double-clicked word (with the space after it) keeps the text; the address alone changes only the address', async (h) => {
    await edit(h, THREE, {}, async (v, host) => {
      await caret(v, 'beta ', { all: true }); // what a double click selects on Windows
      await press(v, 'Control+k');
      await v.page.waitForSelector('.docx-dialog input');
      assert.deepEqual(await v.page.$$eval('.docx-dialog input', (all) => all.map((i) => i.value)), ['', 'beta']);
      await v.page.keyboard.type('https://example.com/b');
      await v.page.keyboard.press('Enter');
      await calm(v);
      assert.equal(last(host).text, undefined, 'the text is not sent');
      assert.equal((await lines(v))[0], 'Alpha beta gamma');
      assert.equal(await v.page.$eval(`${EDITOR} a`, (a) => a.textContent), 'beta');
      assert.match(await xml(host), /<w:t xml:space="preserve"> gamma<\/w:t>/);
      // With another text in the field, only the word is replaced.
      await caret(v, 'Second ', { all: true });
      await press(v, 'Control+k');
      await v.page.waitForSelector('.docx-dialog input');
      await v.page.keyboard.type('https://example.com/c');
      await v.page.keyboard.press('Tab');
      await v.page.keyboard.type('Another');
      await v.page.keyboard.press('Enter');
      await calm(v);
      assert.equal((await lines(v))[1], 'Another line');
      assert.deepEqual(host.refused, []);
    });
  });

  test('Ctrl+E, Ctrl+R, Ctrl+J and Ctrl+L align the text; VS Code does not get the keys', async (h) => {
    await edit(h, THREE, {}, async (v, host) => {
      await caret(v, 'Alpha');
      await v.page.evaluate(() => {
        window.__leaked = [];
        window.addEventListener('keydown', (e) => e.ctrlKey && e.key !== 'Control' && window.__leaked.push(e.key));
      });
      for (const [key, jc] of [['e', 'center'], ['r', 'right'], ['j', 'both']]) {
        await press(v, `Control+${key}`);
        await calm(v);
        assert.match(await xml(host), new RegExp(`<w:jc w:val="${jc}"/>`));
      }
      await press(v, 'Control+l');
      await calm(v);
      assert.doesNotMatch(await xml(host), /<w:jc w:val="(center|right|both)"/);
      assert.deepEqual(await v.page.evaluate(() => window.__leaked), []);
    });
  });

  test('after Replace of the last match the focus is in the find field and Escape closes the bar', async (h) => {
    await edit(h, THREE, {}, async (v) => {
      for (const [find, name] of [['a', 'Replace all'], ['Third', 'Replace']]) {
        await caret(v, 'Second');
        await press(v, 'Control+h');
        await v.page.focus('.docx-find input'); // (with a text to find, Ctrl+H goes to the Replace field)
        await press(v, 'Control+a');
        await v.page.keyboard.type(find);
        await H.becomes(() => v.page.$eval('.docx-find .fv-find-count', (el) => /of \d/.test(el.textContent)), true);
        const btn = await v.page.evaluateHandle((name) => [...document.querySelectorAll('.docx-find button')].find((b) => b.textContent === name), name);
        await btn.click();
        await H.becomes(() => v.page.$eval('.docx-find .fv-find-count', (el) => el.textContent), 'No matches');
        assert.equal(await v.page.evaluate(() => document.querySelector('.docx-find').contains(document.activeElement)), true, name);
        await v.page.keyboard.press('Escape');
        await H.becomes(() => v.page.$eval('.docx-find', (el) => el.hidden), true);
      }
    });
  });

  test('Ctrl+F in the Preview opens Edit with the find bar; a file that cannot be edited says why', async (h) => {
    await h.use(docxEditHost('letter.docx', THREE), { width: 1200, height: 800 }, async (v) => {
      await v.page.click('.docx-page');
      await press(v, 'Control+f');
      await v.page.waitForSelector('.docx-find:not([hidden])');
      await H.becomes(() => v.page.evaluate(() => document.activeElement?.closest('.docx-find') !== null), true);
      assert.match(await status(v), /Find works in Edit/);
    });
    await h.use(docxEditHost('letter.docx', THREE, { editState: { editable: false, reason: 'The file is read-only.' } }), { width: 1200, height: 800 }, async (v) => {
      await v.page.click('.docx-page');
      await press(v, 'Control+f');
      await H.becomes(() => status(v), 'Find works only in Edit. The file is read-only.');
    });
  });

  const GRID = () => X.makeDocx({ body: p(t('Above')) + X.table(['A', 'B', 'C'].map((r) => [1, 2, 3].map((c) => X.cell(p(t(`${r}${c}`)))).join('')), 3) + p(t('Below')) });
  /** Set FS_SHOTS to a folder to look at the pages. */
  const shot = (v, name) => (process.env.FS_SHOTS ? v.page.screenshot({ path: `${process.env.FS_SHOTS}/${name}.png` }) : undefined);
  const picked = (v) => v.page.$$eval('[data-dx-pick]', (all) => all.map((el) => el.textContent));

  test('merge and split cells: the frame shows the cells, all text stays, undo is one step', async (h) => {
    await edit(h, GRID, {}, async (v, host) => {
      await caret(v, 'A1', { to: 'B2' });
      await calm(v);
      assert.deepEqual(await picked(v), ['A1', 'A2', 'B1', 'B2']);
      await shot(v, 'picked');
      await tool(v, 'Table');
      assert.equal(await v.page.$$eval('.fv-menu-item', (all) => all.find((el) => el.textContent.startsWith('Split cell')).getAttribute('aria-disabled')), 'true');
      await item(v, 'Merge cells');
      await calm(v);
      assert.deepEqual(await v.page.$eval(`${EDITOR} td`, (el) => [el.colSpan, el.rowSpan, el.innerText.split(/\n+/)]), [2, 2, ['A1', 'A2', 'B1', 'B2']]);
      assert.deepEqual(await picked(v), []);
      assert.match(await status(v), /merged/);
      assert.equal(host.ops.length, 1);
      // The dialog starts with the parts that the merged cell has.
      await tool(v, 'Table');
      assert.equal(await v.page.$$eval('.fv-menu-item', (all) => all.find((el) => el.textContent.startsWith('Merge cells')).getAttribute('aria-disabled')), 'true');
      await item(v, 'Split cell');
      assert.deepEqual(await v.page.$$eval('.docx-dialog input', (all) => all.map((el) => el.value)), ['2', '2']);
      await v.page.keyboard.press('Enter');
      await calm(v);
      assert.equal(await v.page.$$eval(`${EDITOR} td`, (all) => all.length), 9);
      await press(v, 'Control+z');
      await press(v, 'Control+z');
      await calm(v);
      assert.deepEqual(await v.page.$$eval(`${EDITOR} td`, (all) => all.map((el) => el.textContent)), ['A1', 'A2', 'A3', 'B1', 'B2', 'B3', 'C1', 'C2', 'C3']);
      await caret(v, 'C3');
      await calm(v);
      await tool(v, 'Table');
      await item(v, 'Split cell');
      await v.page.keyboard.type('1');
      await v.page.keyboard.press('Enter');
      assert.match(await v.page.$eval('.docx-dialog-bad', (el) => el.textContent), /2 or more/);
      await v.page.keyboard.press('Backspace');
      await v.page.keyboard.type('3');
      await v.page.keyboard.press('Enter');
      await calm(v);
      assert.equal(await v.page.$$eval(`${EDITOR} tr:last-child td`, (all) => all.length), 5);
      assert.equal(await before$(v), '');
      assert.deepEqual(host.refused, []);
    });
  });

  test('cell colour and borders; the cells of a triple click; Select table', async (h) => {
    await edit(h, GRID, {}, async (v, host) => {
      const box = await v.page.$$eval(`${EDITOR} td p`, (all) => all.slice(0, 1).map((el) => { const r = el.getBoundingClientRect(); return [r.left + 6, r.top + r.height / 2]; })[0]);
      await v.page.mouse.click(box[0], box[1], { count: 3 });
      await calm(v);
      await tool(v, 'Table');
      await item(v, 'Cell colour');
      await v.page.$eval('.fv-menu-item[aria-label="Dark blue"], .fv-swatch-grid .fv-menu-item', (el) => el.click());
      await calm(v);
      assert.equal(last(host).kind, 'cellShade');
      assert.equal(last(host).from.p, last(host).to.p, 'only the cell of the triple click');
      assert.equal(await v.page.$$eval('.docx-fill', (all) => all.length), 1);
      await caret(v, 'A2', { to: 'C3' });
      await calm(v);
      await tool(v, 'Table');
      await item(v, 'Borders');
      await item(v, 'Thick line');
      assert.equal(await v.page.$$eval('.fv-menu-item[aria-checked="true"]', (all) => all.map((el) => el.textContent).join()), 'Thick line3 pt');
      await item(v, 'Line colour');
      await item(v, 'Automatic');
      await item(v, 'Outside borders');
      await calm(v);
      assert.deepEqual([last(host).sides, last(host).line], ['outside', { size: 3, color: null }]);
      assert.equal(await v.page.$$eval(`${EDITOR} td`, (all) => getComputedStyle(all[1]).borderTopWidth), '4px');
      await caret(v, 'C1');
      await calm(v);
      await tool(v, 'Table');
      await item(v, 'Borders');
      await item(v, 'No borders');
      await calm(v);
      assert.equal(await v.page.$$eval(`${EDITOR} td`, (all) => getComputedStyle(all[6]).borderLeftStyle), 'dotted');
      await shot(v, 'borders');
      await tool(v, 'Table');
      await item(v, 'Select table');
      await calm(v);
      assert.equal((await picked(v)).length, 9);
      assert.deepEqual(host.refused, []);
    });
  });

  test('superscript, subscript and case: keys and menu, the selection stays', async (h) => {
    await edit(h, THREE, {}, async (v, host) => {
      await caret(v, 'beta', { all: true });
      await press(v, 'Control+.');
      await calm(v);
      assert.match(await v.page.$eval(`${EDITOR} p`, (el) => el.innerHTML), /<sup>beta<\/sup>/);
      await press(v, 'Control+,');
      await calm(v);
      assert.match(await v.page.$eval(`${EDITOR} p`, (el) => el.innerHTML), /<sub>beta<\/sub>/);
      await tool(v, 'More text formats');
      assert.equal(await v.page.$$eval('.fv-menu-item[aria-checked="true"]', (all) => all.map((el) => el.querySelector('.fv-menu-label').textContent).join()), 'Subscript');
      await item(v, 'Subscript');
      await calm(v);
      assert.doesNotMatch(await xml(host), /vertAlign/);
      for (const want of ['Beta', 'BETA', 'beta']) {
        await press(v, 'Shift+F3');
        await calm(v);
        assert.equal((await lines(v))[0], `Alpha ${want} gamma`);
        assert.equal(await v.page.evaluate(() => getSelection().toString()), want);
      }
      // ("\u00df" has no capital letter here: the keys still go round)
      await v.page.keyboard.type('stra\u00dfe');
      await calm(v);
      for (const want of ['Stra\u00dfe', 'STRA\u00dfE', 'stra\u00dfe']) {
        await press(v, 'Shift+F3');
        await calm(v);
        assert.equal((await lines(v))[0], `Alpha ${want} gamma`);
      }
      // Without a selection: the word, or the sentence; at the caret: the text typed next.
      await caret(v, 'Second', { end: true });
      await tool(v, 'More text formats');
      await item(v, 'UPPER CASE');
      await calm(v);
      assert.equal((await lines(v))[1], 'SECOND line');
      await tool(v, 'More text formats');
      await item(v, 'Sentence case');
      await calm(v);
      assert.equal((await lines(v))[1], 'Second line');
      await press(v, 'Control+.');
      await v.settle();
      await v.page.keyboard.type('2');
      await calm(v);
      assert.match(await xml(host), /<w:vertAlign w:val="superscript"\/><\/w:rPr><w:t>2</);
      await press(v, 'Control+z');
      await calm(v);
      assert.equal((await lines(v))[1], 'Second line');
      assert.deepEqual(host.refused, []);
    });
  });

  test('format painter: a click paints a word, a double click keeps it on, Escape and the keys', async (h) => {
    const PAINT = () => X.makeDocx({ body: p(t('Model', '<w:b/><w:color w:val="C00000"/>'), '<w:jc w:val="center"/>') + p(t('First word here')) + p(t('Second')) + p(t('Third')) });
    await edit(h, PAINT, {}, async (v, host) => {
      const click = async (text, count = 1) => {
        const at = await v.page.evaluate((text) => {
          const walk = document.createTreeWalker(document.querySelector('.docx-edit-page'), NodeFilter.SHOW_TEXT);
          for (let n = walk.nextNode(); n; n = walk.nextNode()) {
            if (!n.data.includes(text)) continue;
            const r = document.createRange();
            r.setStart(n, n.data.indexOf(text) + 1);
            r.setEnd(n, n.data.indexOf(text) + 2);
            const b = r.getBoundingClientRect();
            return [b.left + 1, b.top + b.height / 2];
          }
        }, text);
        await v.page.mouse.click(at[0], at[1], { count });
        await calm(v);
      };
      const pressed = () => v.page.$eval('.docx-tools button[aria-label="Format painter"]', (b) => b.getAttribute('aria-pressed'));
      const bold = () => v.page.$$eval(`${EDITOR} strong`, (all) => all.map((el) => el.textContent));
      // Letters: only the letters.
      await caret(v, 'Model', { all: true });
      await caret(v, 'odel', { all: true });
      await tool(v, 'Format painter');
      await calm(v);
      assert.equal(await pressed(), 'true');
      assert.match(await status(v), /Format copied/);
      await click('word');
      assert.deepEqual(await bold(), ['Model', 'word']);
      assert.equal(await pressed(), 'false');
      assert.equal(await v.page.$$eval(`${EDITOR} p`, (all) => getComputedStyle(all[1]).textAlign !== 'center'), true);
      // From a caret, with a double click: the paragraph too, as often as wanted.
      await caret(v, 'Model', { end: true });
      const btn = await v.page.$('.docx-tools button[aria-label="Format painter"]');
      await btn.click({ count: 2 });
      await calm(v);
      assert.equal(await pressed(), 'true');
      await click('Second');
      await click('Third');
      assert.equal(await pressed(), 'true');
      assert.deepEqual(await bold(), ['Model', 'word', 'Second', 'Third']);
      assert.equal(await v.page.$$eval(`${EDITOR} p`, (all) => getComputedStyle(all[2]).textAlign), 'center');
      await v.page.keyboard.press('Escape');
      await v.settle();
      assert.equal(await pressed(), 'false');
      assert.equal(host.ops.length, 3);
      await click('here');
      assert.equal(host.ops.length, 3);
      // Keys.
      await press(v, 'Control+Alt+c');
      await calm(v);
      await caret(v, 'Third', { all: true });
      await press(v, 'Control+Alt+v');
      await calm(v);
      assert.deepEqual(await bold(), ['Model', 'word', 'Second']);
      assert.deepEqual(host.refused, []);
    });
  });

  test('comments: add on a selection, change, delete, undo; the keyboard keeps its place', async (h) => {
    await edit(h, THREE, {}, async (v, host) => {
      await caret(v, 'beta', { all: true });
      await press(v, 'Control+Alt+m');
      await v.page.waitForSelector('.docx-dialog textarea');
      await v.page.keyboard.press('Tab');
      assert.ok(await v.page.evaluate(() => document.activeElement.value.length > 0), 'the name is there');
      await v.page.keyboard.down('Control');
      await v.page.keyboard.press('a');
      await v.page.keyboard.up('Control');
      await v.page.keyboard.type('Kim Lee');
      await v.page.keyboard.press('Enter');
      assert.match(await v.page.$eval('.docx-dialog-bad', (el) => el.textContent), /Type the text/);
      await v.page.keyboard.type('Why?');
      await v.page.keyboard.press('Enter');
      await v.page.keyboard.type('Line two');
      await shot(v, 'comment-dialog');
      await press(v, 'Control+Enter');
      await calm(v);
      assert.deepEqual([last(host).kind, last(host).text, last(host).author], ['commentAdd', 'Why?\nLine two', 'Kim Lee']);
      assert.match(await xml(host), /<w:commentRangeStart w:id="\d+"\/><w:r><w:t>beta<\/w:t><\/w:r><w:commentRangeEnd/);
      assert.equal(await v.page.evaluate(() => getSelection().toString()), 'beta');
      const cards = () => v.page.$$eval('.docx-comment-card', (all) => all.map((el) => el.querySelector('.docx-comment-text').textContent));
      assert.ok((await cards()).includes('Why?\nLine two'));
      await shot(v, 'comments');
      // The name is known the next time; a word without a selection.
      await caret(v, 'Third', { end: true });
      await tool(v, 'Insert');
      await item(v, 'Comment');
      await v.page.waitForSelector('.docx-dialog textarea');
      assert.equal(await v.page.$eval('.docx-dialog input', (el) => el.value), 'Kim Lee');
      await v.page.keyboard.type('Next');
      await press(v, 'Control+Enter');
      await calm(v);
      const n = (await cards()).length;
      const press$ = (label) => v.page.$$eval('.docx-comment-card', (all, label) => [...all[all.length - 1].querySelectorAll('button')].find((b) => b.getAttribute('aria-label')?.startsWith(label)).click(), label);
      await press$('Change');
      await v.page.keyboard.type(' one');
      await press(v, 'Control+Enter');
      await calm(v);
      assert.equal((await cards()).pop(), 'Next one');
      assert.equal(await v.page.evaluate(() => document.activeElement.className), 'docx-comment');
      await press$('Delete');
      await calm(v);
      assert.equal((await cards()).length, n - 1);
      assert.match(await status(v), /Comment deleted/);
      assert.equal(await v.page.evaluate(() => document.activeElement.className), 'docx-comment');
      await press(v, 'Control+z');
      await calm(v);
      assert.equal((await cards()).length, n);
      assert.deepEqual(host.refused, []);
    });
  });

  test('comments: reply, resolve and open again; the thread stays together', async (h) => {
    await edit(h, EVERYTHING, {}, async (v, host) => {
      await tool(v, 'Comments');
      const card = (n, label) => v.page.evaluate((n, label) => {
        const btn = [...document.querySelectorAll('.docx-comment-card')[n].querySelectorAll('button')].find((b) => b.getAttribute('aria-label')?.startsWith(label));
        btn?.click();
        return !!btn;
      }, n, label);
      await card(0, 'Answer');
      await v.page.waitForSelector('.docx-dialog textarea');
      await v.page.keyboard.type('Looks good');
      await press(v, 'Control+Enter');
      await calm(v);
      assert.deepEqual([last(host).kind, last(host).id, last(host).text], ['commentReply', '7', 'Looks good']);
      assert.equal(await v.page.$eval('.docx-comment-answer', (el) => el.contains(document.activeElement)), true);
      assert.equal(await card(1, 'Answer'), false);
      await card(0, 'Resolve');
      await calm(v);
      assert.equal(await v.page.$$eval('.docx-comment-done', (list) => list.length), 2);
      assert.match(await v.page.$eval('.docx-comment-card', (el) => el.textContent), /Resolved/);
      await shot(v, 'comment-thread');
      await card(0, 'Open');
      await calm(v);
      assert.equal(await v.page.$('.docx-comment-done'), null);
      await press(v, 'Control+z');
      await calm(v);
      assert.equal(await v.page.$$eval('.docx-comment-done', (list) => list.length), 2);
      assert.deepEqual(host.refused, []);
    });
  });

  test('notes: add with the menu and the keys, change, delete with the keyboard and in the list', async (h) => {
    await edit(h, EVERYTHING, {}, async (v, host) => {
      await caret(v, 'Plain', { end: true });
      await press(v, 'Control+Alt+f');
      await v.page.waitForSelector('.docx-dialog textarea');
      await v.page.keyboard.type('My note');
      await shot(v, 'note-dialog');
      await press(v, 'Control+Enter');
      await calm(v);
      assert.deepEqual([last(host).kind, last(host).note, last(host).text], ['noteAdd', 'footnote', 'My note']);
      assert.equal(await before$(v), 'Plain[1]');
      const notes = () => v.page.$$eval('.docx-note-text', (all) => all.map((el) => el.textContent));
      assert.deepEqual(await notes(), ['1 My note', '2 The note.']);
      await tool(v, 'Insert');
      await item(v, 'Endnote');
      await v.page.waitForSelector('.docx-dialog textarea');
      await v.page.keyboard.type('Last');
      await press(v, 'Control+Enter');
      await calm(v);
      assert.deepEqual(await notes(), ['1 My note', 'i Last', '2 The note.']);
      // A double click on the mark opens the note.
      await v.page.evaluate(() => {
        const el = [...document.querySelectorAll('.docx-edit-page [data-lock="note"]')].find((x) => x.textContent === '[1]');
        el.dispatchEvent(new MouseEvent('click', { bubbles: true, cancelable: true, detail: 2 }));
      });
      await v.page.waitForSelector('.docx-dialog textarea');
      await v.page.keyboard.type('!');
      await press(v, 'Control+Enter');
      await calm(v);
      assert.equal((await notes())[0], '1 My note!');
      await v.page.$eval('.docx-notes', (el) => el.scrollIntoView());
      await shot(v, 'notes');
      // Backspace: the first press selects the note, the second deletes it.
      await caret(v, ' text with ', {});
      const count = host.ops.length;
      await press(v, 'Backspace');
      await calm(v);
      assert.equal(host.ops.length, count);
      assert.match(await status(v), /again to delete/);
      await press(v, 'Backspace');
      await calm(v);
      assert.deepEqual([last(host).kind, last(host).id], ['noteDelete', 'endnote:1']);
      await v.page.evaluate(() => document.querySelector('.docx-note [aria-label^="Delete"]').click());
      await calm(v);
      assert.deepEqual(await notes(), ['1 The note.']);
      await press(v, 'Control+z');
      await calm(v);
      assert.deepEqual(await notes(), ['1 My note!', '2 The note.']);
      assert.deepEqual(host.refused, []);
    });
  });

  test('a comment where Word has none is refused before anything is typed', async (h) => {
    await edit(h, EVERYTHING, {}, async (v, host) => {
      for (const [text, want] of [['Header, page', /headers and footers/], ['In a block control', /kept as it is/]]) {
        await caret(v, text);
        await press(v, 'Control+Alt+m');
        await calm(v);
        assert.match(await status(v), want);
        assert.equal(await v.page.$('.docx-dialog'), null);
      }
      assert.equal(host.ops.length, 0);
    });
  });

  for (const theme of ['dark', 'hc', 'hcl']) {
    test(`cells with colours and lines can be read in the theme ${theme}`, async (h) => {
      const body = p(t('Text')) + X.table([
        X.cell(p(t('dark')), '<w:shd w:val="clear" w:color="auto" w:fill="1F3864"/>') + X.cell(p(t('light')), '<w:shd w:val="clear" w:color="auto" w:fill="FFF2CC"/>'),
        X.cell(p(t('thick')), '<w:tcBorders><w:top w:val="single" w:sz="24" w:color="000000"/><w:left w:val="nil"/></w:tcBorders>') + X.cell(p(t('red')), '<w:tcBorders><w:bottom w:val="dashed" w:sz="12" w:color="C00000"/></w:tcBorders>'),
      ], 2);
      await edit(h, () => X.makeDocx({ body }), { theme }, async (v) => {
        const [dark, light, page] = await v.page.$$eval(`${EDITOR} td`, (all) => [getComputedStyle(all[0].querySelector('p')).color, getComputedStyle(all[1].querySelector('p')).color, getComputedStyle(all[2]).borderTopColor !== 'rgb(0, 0, 0)' || !document.body.matches('.vscode-dark')]);
        assert.deepEqual([dark, light, page], ['rgb(255, 255, 255)', 'rgb(0, 0, 0)', true]);
        await caret(v, 'dark', { to: 'light' });
        await calm(v);
        await shot(v, `theme-${theme}`);
      });
    });
  }

  test('page break, line, header and footer, comments and tracked changes', async (h) => {
    await edit(h, EVERYTHING, {}, async (v, host) => {
      await caret(v, 'Plain', { end: true });
      await press(v, 'Control+Enter');
      await calm(v);
      assert.match(await xml(host), /<w:br w:type="page"\/>/);
      await tool(v, 'Insert');
      await item(v, 'Horizontal line');
      await calm(v);
      assert.match(await xml(host), /<w:pBdr>/);
      await caret(v, 'Header, page');
      await v.page.keyboard.type('My ');
      await calm(v);
      assert.match(await xml(host, 'word/header1.xml'), /My Header, page/);
      await tool(v, 'Insert');
      await item(v, 'Footer');
      await calm(v);
      await v.page.keyboard.type('Foot');
      await calm(v);
      const zip = await JSZip.loadAsync(await host.build());
      const foot = Object.keys(zip.files).filter((n) => /word\/footer\d*\.xml$/.test(n));
      assert.ok(foot.length, 'a footer part');
      assert.match(await zip.file(foot[0]).async('string'), /Foot/);
      await tool(v, 'Comments');
      assert.match(await v.page.$eval('.docx-side', (el) => el.textContent), /Ann.*Please check/);
      await tool(v, 'Changes');
      await item(v, 'Accept all');
      await calm(v);
      const doc = await xml(host);
      assert.doesNotMatch(doc, /<w:(ins|del|rPrChange) /);
      assert.match(doc, />new</);
      assert.doesNotMatch(doc, /old /);
      assert.deepEqual(host.refused, []);
    });
  });

  test('track changes: switch, typing, Backspace over deleted text, replace, joined paragraphs, format', async (h) => {
    await edit(h, THREE, {}, async (v, host) => {
      await caret(v, 'Alpha', { end: true });
      await press(v, 'Control+Shift+e');
      await calm(v);
      assert.match(await status(v), /Track changes is on/);
      assert.equal(await v.page.$eval('.docx-app', (el) => el.classList.contains('docx-tracking')), true);
      // Backspace: each letter is marked and the caret steps before it.
      for (let i = 0; i < 3; i++) await press(v, 'Backspace');
      await calm(v);
      assert.equal(await v.page.$eval(`${EDITOR} del`, (el) => el.textContent), 'pha');
      assert.equal(await before$(v), 'Al');
      await v.page.keyboard.type('LL');
      await press(v, 'Backspace');
      await calm(v);
      assert.equal(await v.page.$eval(`${EDITOR} ins`, (el) => el.textContent), 'L');
      // Delete steps over the deleted text.
      await press(v, 'Delete');
      await press(v, 'Delete');
      await calm(v);
      assert.equal(await v.page.$eval(`${EDITOR} del`, (el) => el.textContent), 'pha b');
      await caret(v, 'gamma', { all: true });
      await v.page.keyboard.type('GAMMA');
      await calm(v);
      assert.equal((await lines(v))[0], 'AlLpha beta GAMMAgamma');
      assert.equal(await before$(v), 'AlLpha beta GAMMA');
      // The end of the paragraph: marked, both stay on the page; a second time the caret only goes there.
      await caret(v, 'Second', {});
      await press(v, 'Backspace');
      await calm(v);
      assert.equal((await lines(v)).length, 3);
      assert.equal(await v.page.$$eval(`${EDITOR} [data-mark="del"]`, (list) => list.length), 1);
      await caret(v, 'Second', {});
      const ops = host.ops.length;
      await press(v, 'Backspace');
      await calm(v);
      assert.equal(host.ops.length, ops);
      assert.equal(await before$(v), (await lines(v))[0]);
      await caret(v, 'Third', { all: true });
      await press(v, 'Control+b');
      await calm(v);
      assert.equal(await v.page.$eval(`${EDITOR} [data-rev="format"]`, (el) => el.textContent), 'Third');
      assert.deepEqual(host.refused, []);
      await tool(v, 'Changes (');
      await item(v, 'Accept all');
      await calm(v);
      assert.deepEqual(await lines(v), ['AlLeta GAMMASecond line', 'Third']);
      // Off again: nothing is marked.
      await press(v, 'Control+Shift+e');
      await calm(v);
      await caret(v, 'Third', { end: true });
      await v.page.keyboard.type('!');
      await calm(v);
      assert.doesNotMatch(await xml(host), /<w:(ins|del) /);
    });
  });

  test('track changes: the menu finds each change and accepts or rejects it; the name; copy without deleted text', async (h) => {
    await edit(h, THREE, {}, async (v, host) => {
      await tool(v, 'Changes');
      await item(v, 'Your name');
      await v.page.$eval('.docx-dialog input', (el) => { el.value = 'Mia'; });
      await press(v, 'Enter');
      await tool(v, 'Changes');
      await item(v, 'Track changes');
      await calm(v);
      await caret(v, 'beta', { all: true });
      await v.page.keyboard.type('B');
      await calm(v);
      await caret(v, 'Second', { end: true });
      await press(v, 'Enter');
      await calm(v);
      assert.match(await xml(host), /w:author="Mia"/);
      assert.match(await v.page.$eval(`${EDITOR} ins`, (el) => el.title), /Inserted by Mia/);
      const copied = await v.page.evaluate((sel) => {
        const p = document.querySelector(`${sel} [data-n]`);
        getSelection().setBaseAndExtent(p.firstChild, 0, p.lastChild, p.lastChild.textContent.length);
        const data = new DataTransfer();
        p.dispatchEvent(new ClipboardEvent('copy', { clipboardData: data, bubbles: true, cancelable: true }));
        return [data.getData('text/plain'), data.getData('text/html')];
      }, EDITOR);
      assert.equal(copied[0], 'Alpha B gamma');
      assert.doesNotMatch(copied[1], /beta/);
      await caret(v, 'Alpha', {});
      await tool(v, 'Changes (');
      await item(v, 'Next change');
      await tool(v, 'Changes (');
      await item(v, 'Accept this');
      await calm(v);
      assert.equal(await v.page.$$eval(`${EDITOR} ins`, (list) => list.length), 0);
      await tool(v, 'Changes (');
      await item(v, 'Next change');
      await tool(v, 'Changes (');
      await item(v, 'Reject this');
      await calm(v);
      assert.equal((await lines(v))[0], 'Alpha Bbeta gamma');
      await tool(v, 'Changes (');
      await item(v, 'Next change');
      await tool(v, 'Changes (');
      await item(v, 'Reject this');
      await calm(v);
      assert.deepEqual(await lines(v), ['Alpha Bbeta gamma', 'Second line', 'Third']);
      assert.equal(await v.page.$eval('.docx-tools [title="Tracked changes"]', (el) => el.textContent), 'Changes');
      assert.deepEqual(host.refused, []);
    });
  });

  test('pieces that FileStudio keeps cannot be typed into, and a refused edit shows the document again', async (h) => {
    await edit(h, EVERYTHING, {}, async (v, host) => {
      const was = await lines(v);
      await v.page.evaluate(() => {
        const el = document.querySelector('.docx-edit-page [data-lock="control"]');
        getSelection().collapse(el.firstChild, 2);
      });
      await v.page.keyboard.type('zz');
      await calm(v);
      await caret(v, 'In a block');
      await v.page.keyboard.type('z');
      assert.match(await status(v), /kept as it is/);
      const now = await lines(v);
      const xmlNow = await xml(host);
      assert.match(xmlNow, /<w:sdtContent><w:r>(?:<w:rPr\/>)?<w:t[^>]*>inside<\/w:t><\/w:r><\/w:sdtContent>/);
      if (now.join() !== was.join()) await press(v, 'Control+z');
      await calm(v);
      // The document changed in another panel while this one typed: the typed text is refused, the page shows the document.
      await caret(v, 'Item two', { end: true });
      host.minBase = host.version + 1;
      await v.page.keyboard.type('LOST');
      await calm(v);
      assert.equal(host.refused.length, 1);
      assert.ok(!(await lines(v)).join().includes('LOST'));
      assert.notEqual(await status(v), '');
      await v.page.keyboard.type('ok');
      await calm(v);
      assert.ok((await lines(v)).includes('Item twook'));
    });
  });

  test('a change from another panel moves the caret with the text', async (h) => {
    await edit(h, THREE, {}, async (v, host) => {
      await caret(v, 'Third', { end: true });
      await v.settle();
      const id = Number(await v.page.$eval(`${EDITOR} > :first-child`, (el) => el.dataset.b));
      const made = await host.engine.apply(host.engine.parse({ kind: 'text', from: { p: id, o: 0 }, to: { p: id, o: 0 }, text: 'Zero\n' }));
      host.done.push(made);
      host.version++;
      await v.push({ type: 'engineChange', version: host.version, change: made.change, origin: 'edit' });
      await v.settle();
      assert.deepEqual(await lines(v), ['Zero', 'Alpha beta gamma', 'Second line', 'Third']);
      assert.equal(await before$(v), 'Third');
      await v.page.keyboard.type('!');
      await calm(v);
      assert.equal((await lines(v)).pop(), 'Third!');
      assert.deepEqual(host.refused, []);
    });
  });

  test('typing goes on at the right place when another panel changes the same paragraph', async (h) => {
    const insert = (o, text, to = o) => ({ kind: 'text', from: { p: 1, o }, to: { p: 1, o: to }, text });
    for (const slow of [0, 60, 250]) {
      await edit(h, THREE, {}, async (v, host) => {
        await caret(v, 'beta', { end: true });
        host.slow = slow;
        const typing = v.page.keyboard.type('abcdefghijklmnopqrstuvwxyz0123', { delay: 40 });
        await v.after(300);
        await v.push(await host.other(insert(0, 'OTHER PANEL ')));
        await typing;
        await calm(v);
        host.slow = 0;
        await calm(v);
        const [line] = await lines(v);
        assert.match(line, /^OTHER PANEL Alpha beta[a-z]*0123 gamma$/, `slow ${slow}`);
        assert.notEqual(await status(v), '');
        // Without letters under way: the caret moves with the text.
        await v.push(await host.other(insert(0, 'X')));
        await v.page.keyboard.type('!');
        await calm(v);
        assert.equal((await lines(v))[0], `X${line.replace('0123', '0123!')}`);
      });
    }
    // The text around the caret is not there any more: no letter goes to a wrong place.
    await edit(h, THREE, {}, async (v, host) => {
      await caret(v, 'beta', { end: true });
      await v.push(await host.other(insert(0, 'All new', 16)));
      await v.page.keyboard.type('zz');
      await calm(v);
      assert.deepEqual(await lines(v), ['All new', 'Second line', 'Third']);
      assert.match(await status(v), /Click where you want to go on/);
      await caret(v, 'Third', { end: true });
      await v.page.keyboard.type('zz');
      await calm(v);
      assert.equal((await lines(v))[2], 'Thirdzz');
    });
    // While an input method is open.
    await edit(h, THREE, {}, async (v, host) => {
      const cdp = await v.page.createCDPSession();
      await caret(v, 'beta', { end: true });
      await cdp.send('Input.imeSetComposition', { text: 'に', selectionStart: 1, selectionEnd: 1 });
      await v.push(await host.other(insert(0, 'OTHER ')));
      await cdp.send('Input.insertText', { text: '日本' });
      await calm(v);
      assert.equal((await lines(v))[0], 'OTHER Alpha beta日本 gamma');
    });
  });

  test('Ctrl+Z after a format keeps the selection', async (h) => {
    await edit(h, THREE, {}, async (v) => {
      await caret(v, 'Alpha', { all: true });
      await press(v, 'Control+b');
      await calm(v);
      await press(v, 'Control+z');
      await calm(v);
      await v.page.keyboard.type('Omega');
      await calm(v);
      assert.deepEqual(await lines(v), ['Omega beta gamma', 'Second line', 'Third']);
    });
  });

  test('a picture is moved with cut and paste; what a paste would lose is not cut', async (h) => {
    await edit(h, EVERYTHING, {}, async (v, host) => {
      const clip = (type, data) =>
        v.page.evaluate(
          (type, data) => {
            const dt = new DataTransfer();
            for (const [kind, text] of Object.entries(data ?? {})) dt.setData(kind, text);
            document.activeElement.dispatchEvent(new ClipboardEvent(type, { clipboardData: dt, bubbles: true, cancelable: true }));
            return { 'text/plain': dt.getData('text/plain'), 'text/html': dt.getData('text/html') };
          },
          type, data,
        );
      const pictures = () => v.page.$$eval(`${EDITOR} img`, (l) => l.map((el) => el.closest('[data-n]').textContent.slice(0, 5)));
      assert.deepEqual(await pictures(), ['Pictu']);
      await v.page.click(`${EDITOR} img`);
      const data = await clip('cut');
      await calm(v);
      assert.deepEqual(await pictures(), []);
      await caret(v, 'Plain', { end: true });
      await clip('paste', data);
      await calm(v);
      assert.deepEqual(await pictures(), ['Plain']);
      assert.match(await xml(host), /Plain<\/w:t><\/w:r><w:r><w:drawing>/);
      // The picture between other text.
      await caret(v, 'Plain', { to: 'text with' });
      await clip('cut');
      await calm(v);
      assert.deepEqual(await pictures(), ['Plain']);
      assert.match(await status(v), /cannot be cut together/);
      await caret(v, 'Plain');
      await clip('paste', { 'text/html': '<img alt="x">' });
      await calm(v);
      assert.match(await status(v), /no text and no picture to paste/);
      assert.deepEqual(host.refused, []);
    });
  });

  test('a read-only file can be read in Edit but not changed; without editing there is no Edit button to fail', async (h) => {
    const host = docxEditHost('letter.docx', THREE, { editState: { editable: false, kinds: ['docxEdit'], reason: 'The file is read-only.' } });
    await h.use(host, {}, async (v) => {
      const btn = await v.page.$('.docx-mode-btn[data-mode="edit"]');
      if (btn) await btn.click();
      await v.settle();
      const ed = await v.page.$(EDITOR);
      if (ed) {
        assert.equal(await v.page.$eval(EDITOR, (el) => el.contentEditable), 'false');
        await v.page.click(EDITOR);
        await v.page.keyboard.type('x');
        await calm(v);
      }
      assert.deepEqual(host.ops, []);
      assert.deepEqual(await v.posted('edit'), []);
    });
  });

  test('select all and delete leaves one empty paragraph that can be typed into; the empty page says what to do', async (h) => {
    await edit(h, THREE, {}, async (v, host) => {
      await caret(v, 'Alpha');
      await press(v, 'Control+a');
      await press(v, 'Delete');
      await calm(v);
      assert.deepEqual(await lines(v), ['']);
      assert.match(await v.page.$eval(`${EDITOR} > p`, (el) => getComputedStyle(el, '::before').content), /Type your text here/);
      await v.page.keyboard.type('Fresh start');
      await calm(v);
      assert.deepEqual(await lines(v), ['Fresh start']);
      assert.deepEqual(host.refused, []);
    });
    // A text that ends with a table and an empty paragraph.
    await edit(h, () => X.makeDocx({ body: p(t('Alpha')) + X.table([X.cell(p(t('A1'))) + X.cell(p(t('B1')))], 2) + p('') }), {}, async (v, host) => {
      await caret(v, 'Alpha');
      await press(v, 'Control+a');
      await v.page.keyboard.type('New');
      await calm(v);
      assert.deepEqual(await lines(v), ['New']);
      assert.deepEqual(host.refused, []);
    });
  });

  test('back in the Preview the changed document is shown, and Edit goes on', async (h) => {
    await edit(h, THREE, {}, async (v, host) => {
      await caret(v, 'Third', { end: true });
      await v.page.keyboard.type(' changed');
      await v.page.click('.docx-mode-btn[data-mode="preview"]');
      await v.page.waitForFunction(() => /Third changed/.test(document.querySelector('.docx-view:not(.docx-edit) .docx-page')?.textContent ?? ''));
      assert.match(await status(v), /simple reading view/);
      await v.page.click('.docx-mode-btn[data-mode="edit"]');
      await v.page.waitForSelector(EDITOR);
      await calm(v);
      assert.equal((await lines(v))[2], 'Third changed');
    });
  });

  for (const width of [1200, 700, 420, 300]) {
    test(`the bars fit at ${width} px, every tool has a name and can be reached`, async (h) => {
      await edit(h, EVERYTHING, { width, height: 700 }, async (v) => {
        const bad = await v.page.evaluate(() => {
          const out = [];
          const shown = [...document.querySelectorAll('.docx-bar button, .docx-tools button')].filter((b) => b.offsetParent);
          for (const b of shown) {
            const r = b.getBoundingClientRect();
            if (r.right > innerWidth + 0.5 || r.left < 0) out.push(`outside: ${b.getAttribute('aria-label') || b.textContent} ${r.right}`);
            if (!(b.getAttribute('aria-label') || b.textContent).trim()) out.push(`no name: ${b.outerHTML.slice(0, 80)}`);
          }
          if (document.documentElement.scrollWidth > innerWidth) out.push('the page scrolls sideways');
          if ([...document.querySelectorAll('.docx-tools button')].filter((b) => b.offsetParent && b.tabIndex === 0).length !== 1) out.push('one tab stop');
          return out;
        });
        assert.deepEqual(bad, []);
        if (width < 700) {
          await caret(v, 'Plain', { all: true });
          await tool(v, 'More');
          await item(v, 'Strikethrough');
          await calm(v);
          assert.match(await v.page.$eval(`${EDITOR} > :nth-child(2)`, (el) => el.innerHTML), /<s>|line-through/);
        }
      });
    });
  }

  const field = (v, label) => v.page.evaluateHandle((label) => [...document.querySelectorAll('.docx-dialog label')].find((el) => el.textContent.startsWith(label)).querySelector('input, select, textarea'), label);
  const choose = async (v, label, text) => {
    const el = await field(v, label);
    await el.evaluate((el, text) => {
      const to = [...el.options].find((o) => o.textContent.trim() === text);
      if (!to) throw new Error(`no "${text}": ${[...el.options].map((o) => o.textContent)}`);
      el.value = to.value;
      el.dispatchEvent(new Event('change', { bubbles: true }));
    }, text);
  };
  const fill = async (v, label, text) => {
    const el = await field(v, label);
    await el.evaluate((el) => (el.focus(), el.select()));
    await v.page.keyboard.type(text);
  };
  const valueOf = async (v, label) => (await field(v, label)).evaluate((el) => el.value);
  const button = (v, text) => v.page.evaluate((text) => [...document.querySelectorAll('.docx-dialog button')].find((b) => b.textContent === text || b.getAttribute('aria-label') === text).click(), text);
  const open = async (v, name) => {
    await tool(v, 'Insert');
    await item(v, name);
    await v.page.waitForSelector('.docx-dialog');
  };
  const said = (v) => v.page.$eval('.docx-dialog-bad', (el) => el.textContent);
  const status = (v) => v.page.$eval('.md-status', (el) => el.textContent);

  test('an own copy that went through the Windows clipboard is pasted without extra lines', async (h) => {
    await edit(h, THREE, {}, async (v) => {
      await caret(v, 'beta', { all: true });
      const html = await v.page.evaluate(() => {
        const dt = new DataTransfer();
        document.activeElement.dispatchEvent(new ClipboardEvent('copy', { clipboardData: dt, bubbles: true, cancelable: true }));
        return dt.getData('text/html');
      });
      await caret(v, 'Third', { end: true });
      await paste(v, { 'text/plain': 'beta', 'text/html': `<html>\r\n<body>\r\n<!--StartFragment-->${html}<!--EndFragment-->\r\n</body>\r\n</html>` });
      await calm(v);
      assert.deepEqual(await lines(v), ['Alpha beta gamma', 'Second line', 'Thirdbeta']);
    });
  });

  test('keys after a menu and a click beside the text go to the text', async (h) => {
    await edit(h, THREE, {}, async (v) => {
      await caret(v, 'Alpha');
      await v.page.click('.docx-tool-style');
      await press(v, 'Escape');
      await v.page.keyboard.type('1');
      await calm(v);
      assert.equal((await lines(v))[0], '1Alpha beta gamma', 'a menu opened with the mouse');
      await v.page.focus('.docx-tool-style');
      await press(v, 'Enter');
      await press(v, 'Escape');
      assert.equal(await v.page.evaluate(() => document.activeElement.classList.contains('docx-tool-style')), true, 'a menu opened with the keys goes back to its button');
      const at = await v.page.evaluate(() => {
        const page = document.querySelector('.docx-edit-page').getBoundingClientRect();
        const line = document.querySelectorAll('.docx-edit-page [data-n]')[1].getBoundingClientRect();
        return [page.left + 4, line.top + line.height / 2];
      });
      await v.page.mouse.click(...at);
      await v.page.keyboard.type('2');
      await calm(v);
      assert.equal((await lines(v))[1], '2Second line');
    });
  });

  test('outline: of thousands of headings only the lines on screen are drawn', async (h) => {
    const build = () => X.makeDocx({ bare: true, body: Array.from({ length: 1500 }, (_, i) => p(t(`Part ${i}`), `<w:outlineLvl w:val="${i % 5 ? 1 : 0}"/>`)).join('') });
    await edit(h, build, {}, async (v) => {
      await v.page.click('.docx-outline-btn');
      await v.settle();
      const drawn = () => v.page.$$eval('.docx-outline .pdf-outline-link', (all) => all.map((el) => el.checkVisibility({ contentVisibilityAuto: true })));
      await v.after(300);
      const now = await drawn();
      assert.equal(now.length, 1500);
      assert.equal(now[0], true);
      assert.ok(now.filter(Boolean).length < 200, `${now.filter(Boolean).length} lines are drawn`);
      await v.page.evaluate(() => [...document.querySelectorAll('.docx-outline .pdf-outline-link')].pop().scrollIntoView());
      await v.after(300);
      assert.equal((await drawn())[1499], true);
      const [inside, lines] = await v.page.$eval('.docx-outline', (el) => [el.scrollHeight, 1500 * 30]);
      assert.ok(Math.abs(inside - lines) < 60, `${inside} high`);
    });
  });

  test('a paragraph style of the user is shown in Edit', async (h) => {
    const styles = `${X.HEAD}<w:styles ${X.NS}><w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/></w:style><w:style w:type="paragraph" w:customStyle="1" w:styleId="Box"><w:name w:val="Box"/><w:rPr><w:b/><w:color w:val="C00000"/></w:rPr></w:style></w:styles>`;
    const own = '<w:pStyle w:val="Box"/>';
    await edit(h, () => X.makeDocx({ parts: { 'word/styles.xml': styles }, body: p(t('Loud ') + t('auto', '<w:b w:val="0"/><w:color w:val="auto"/>'), own) + p(t('Normal')) }), {}, async (v) => {
      const looks = await v.page.evaluate((sel) => {
        const look = (el) => [getComputedStyle(el).fontWeight, getComputedStyle(el).color];
        const [a, b] = document.querySelectorAll(`${sel} [data-n]`);
        return [look(a), look(a.querySelector('span')), look(b)];
      }, EDITOR);
      assert.equal(looks[0][0], '700');
      assert.match(looks[0][1], /^oklch\(0\.507\d* 0\.208\d* 29\./, 'C00000');
      assert.equal(looks[1][0], '400');
      assert.match(looks[1][1], /^oklch\(0 0 /, 'automatic colour: black again');
    });
  });

  const CHAPTERS = () => X.makeDocx({ body: p(t('See the price')) + p(t('One'), '<w:pStyle w:val="berschrift1"/>') + p(t('Text of one')) + p(t('Two'), '<w:pStyle w:val="berschrift1"/>') + p(t('The price is 5')) });
  const jump = async (v, text) => {
    await v.page.keyboard.down('Control');
    await v.page.evaluate((text) => [...document.querySelectorAll('.docx-edit-page a')].find((a) => a.textContent === text).scrollIntoView(), text);
    const at = await v.page.evaluate((text) => { const b = [...document.querySelectorAll('.docx-edit-page a')].find((a) => a.textContent === text).getBoundingClientRect(); return [b.left + b.width / 2, b.top + b.height / 2]; }, text);
    await v.page.mouse.click(...at);
    await v.page.keyboard.up('Control');
    await calm(v);
    return v.page.evaluate(() => { const s = getSelection(); return (s.focusNode instanceof Element ? s.focusNode : s.focusNode.parentElement).closest('[data-n]').textContent; });
  };

  test('bookmarks: add, link to one and to a heading, jump, change, delete', async (h) => {
    await edit(h, CHAPTERS, {}, async (v, host) => {
      await caret(v, 'price is', { all: true });
      await open(v, 'Bookmark');
      await v.page.keyboard.type('1st');
      await press(v, 'Enter');
      assert.match(await said(v), /starts with a letter/);
      await fill(v, 'Name', 'The price');
      await press(v, 'Enter');
      await calm(v);
      assert.match(await xml(host), /w:name="The_price"\/><w:r><w:t[^>]*>price is</);
      await open(v, 'Bookmark');
      await shot(v, 'bookmarks');
      await fill(v, 'Name', 'the_PRICE');
      await press(v, 'Enter');
      assert.match(await said(v), /used already/);
      await press(v, 'Escape');
      // A link to the bookmark.
      await caret(v, 'the price', { all: true });
      await press(v, 'Control+k');
      await v.page.waitForSelector('.docx-dialog');
      await v.page.keyboard.type('#nowhere');
      await press(v, 'Enter');
      assert.match(await said(v), /no bookmark with the name “nowhere”/);
      await choose(v, 'Or a place', 'Bookmark: The_price');
      assert.equal(await (await field(v, 'Address')).evaluate((el) => el.disabled), true);
      await shot(v, 'link-place');
      await button(v, 'Insert');
      await calm(v);
      assert.match(await xml(host), /w:anchor="The_price"/);
      assert.equal(await jump(v, 'the price'), 'The price is 5');
      // The dialog shows where it goes; a heading instead.
      await caret(v, 'the price');
      await press(v, 'ArrowRight');
      await press(v, 'Control+k');
      await v.page.waitForSelector('.docx-dialog');
      assert.equal(await valueOf(v, 'Or a place'), '#The_price');
      await choose(v, 'Or a place', 'Two');
      await button(v, 'Change');
      await calm(v);
      assert.match(await xml(host), /w:anchor="_Ref200000001"/);
      assert.equal(await jump(v, 'the price'), 'Two');
      await caret(v, 'the price');
      await press(v, 'ArrowRight');
      await press(v, 'Control+k');
      await v.page.waitForSelector('.docx-dialog');
      assert.notEqual(await valueOf(v, 'Or a place'), '', 'the heading is chosen');
      await press(v, 'Escape');
      // An empty place gets the text of the heading.
      await caret(v, 'Text of one', { end: true });
      await press(v, 'Control+k');
      await v.page.waitForSelector('.docx-dialog');
      await choose(v, 'Or a place', 'One');
      await button(v, 'Insert');
      await calm(v);
      assert.equal((await lines(v))[2], 'Text of oneOne');
      // Go to and delete.
      await open(v, 'Bookmark');
      await button(v, 'The_price');
      await calm(v);
      assert.equal(await before$(v), 'The ');
      await open(v, 'Bookmark');
      await button(v, 'Delete the bookmark The_price');
      await calm(v);
      assert.match(await status(v), /is deleted\.$/);
      assert.ok(!(await xml(host)).includes('The_price'));
      await press(v, 'Control+z');
      await calm(v);
      assert.match(await xml(host), /The_price/);
      assert.deepEqual(host.refused, []);
    });
  });

  test('bookmarks: the message counts the links that lose their place; a dead link says so', async (h) => {
    const body = p(`<w:hyperlink w:anchor="spot">${t('go')}</w:hyperlink>`) + p(`<w:bookmarkStart w:id="5" w:name="Spot"/>${t('Here')}<w:bookmarkEnd w:id="5"/>`);
    await edit(h, () => X.makeDocx({ body }), {}, async (v, host) => {
      assert.equal(await jump(v, 'go'), 'Here');
      await open(v, 'Bookmark');
      await button(v, 'Delete the bookmark Spot');
      await calm(v);
      assert.match(await status(v), /1 link goes nowhere now/);
      await jump(v, 'go');
      assert.match(await status(v), /not in the document/);
      assert.match(await xml(host), /w:anchor="spot"/);
    });
  });

  test('page setup: paper, orientation and margins; only changed values are sent; a section or all', async (h) => {
    const sect = (w, hh) => `<w:sectPr><w:pgSz w:w="${w}" w:h="${hh}"/><w:pgMar w:top="1417" w:right="1417" w:bottom="1134" w:left="1417" w:header="708" w:footer="708" w:gutter="0"/></w:sectPr>`;
    await edit(h, () => X.makeDocx({ bare: true, body: p(t('First')) + p(t('End one'), sect(11906, 16838)) + p(t('Last')), sect: sect(12240, 15840) }), {}, async (v, host) => {
      await caret(v, 'First');
      await open(v, 'Page setup');
      await shot(v, 'page-setup');
      const shown = async () => Promise.all(['Paper', 'Orientation', 'Width', 'Height', 'Top', 'Left', 'Apply'].map((x) => valueOf(v, x)));
      assert.deepEqual(await shown(), ['A4', 'portrait', '21', '29.7', '2.5', '2.5', 'one']);
      await choose(v, 'Orientation', 'Landscape');
      assert.deepEqual((await shown()).slice(0, 4), ['A4', 'landscape', '29.7', '21']);
      await fill(v, 'Left', '3,5');
      await button(v, 'Apply');
      await calm(v);
      assert.deepEqual({ ...last(host).set, left: Math.round(last(host).set.left * 10) / 10 }, { landscape: true, left: 99.2 });
      let xmls = (await xml(host)).match(/<w:sectPr.*?<\/w:sectPr>/gs);
      assert.match(xmls[0], /<w:pgSz w:w="16838" w:h="11906" w:orient="landscape"\/><w:pgMar w:top="1417" w:right="1417" w:bottom="1134" w:left="1984"/);
      assert.equal(xmls[1], sect(12240, 15840));
      await open(v, 'Page setup');
      await choose(v, 'Paper', 'Letter');
      assert.deepEqual((await shown()).slice(0, 4), ['Letter', 'landscape', '27.94', '21.59']);
      await choose(v, 'Apply', 'Whole document');
      await button(v, 'Apply');
      await calm(v);
      assert.deepEqual(last(host).set, { size: [612, 792] });
      // A typed size turns the page and finds the name of the paper.
      await open(v, 'Page setup');
      await fill(v, 'Width', '14.8');
      assert.equal(await valueOf(v, 'Paper'), '');
      assert.equal(await valueOf(v, 'Orientation'), 'portrait');
      await fill(v, 'Height', '21');
      assert.equal(await valueOf(v, 'Paper'), 'A5');
      await fill(v, 'Top', '99');
      await button(v, 'Apply');
      assert.match(await said(v), /margins from 0/);
      await fill(v, 'Top', '2');
      await button(v, 'Apply');
      await calm(v);
      xmls = (await xml(host)).match(/<w:sectPr.*?<\/w:sectPr>/gs);
      assert.match(xmls[0], /<w:pgSz w:w="839\d" w:h="1190\d"\/><w:pgMar w:top="1134"/);
      const ops = host.ops.length;
      await open(v, 'Page setup');
      await button(v, 'Apply');
      await calm(v);
      assert.equal(host.ops.length, ops, 'nothing changed: nothing sent');
      assert.deepEqual(host.refused, []);
    });
  });

  test('page setup: a section that cannot be read says why, without a dialog', async (h) => {
    await edit(h, () => X.makeDocx({ body: p(t('X')), sect: '<w:sectPr><w:pgSz w:w="21cm" w:h="16838"/></w:sectPr>' }), {}, async (v) => {
      await caret(v, 'X');
      await tool(v, 'Insert');
      await item(v, 'Page setup');
      await calm(v);
      assert.equal(await v.page.$('.docx-dialog'), null);
      assert.match(await status(v), /unusual form\. Change them in Word/);
    });
  });

  const SPACED = () => X.makeDocx({ body: p(t('go there')) + p(`<w:bookmarkStart w:id="5" w:name="my mark"/>${t('Here')}<w:bookmarkEnd w:id="5"/>`) });
  test('bookmarks: one with a space in its name (from another program) can be linked and found', async (h) => {
    await edit(h, SPACED, {}, async (v, host) => {
      await caret(v, 'go', { all: true });
      await press(v, 'Control+k');
      await v.page.waitForSelector('.docx-dialog');
      await choose(v, 'Or a place', 'Bookmark: my mark');
      await button(v, 'Insert');
      await calm(v);
      assert.deepEqual(host.refused, []);
      assert.match(await xml(host), /w:anchor="my mark"/);
      assert.equal(await jump(v, 'go'), 'Here');
      // Only the words of the link change; its place stays.
      await caret(v, 'go', { all: true });
      await press(v, 'Control+k');
      await v.page.waitForSelector('.docx-dialog');
      await fill(v, 'Text', 'went');
      await button(v, 'Change');
      await calm(v);
      assert.match(await xml(host), /w:anchor="my mark"[^>]*>.*went/);
    });
  });

  test('Ctrl+Z in a dialog never reaches the text: not after an input method, not from a button', async (h) => {
    await edit(h, THREE, {}, async (v, host) => {
      await caret(v, 'Alpha', { end: true });
      const cdp = await v.page.createCDPSession();
      for (const text of ['に', 'にほ']) await cdp.send('Input.imeSetComposition', { text, selectionStart: text.length, selectionEnd: text.length });
      await cdp.send('Input.insertText', { text: '日本' });
      await calm(v);
      const was = await lines(v);
      assert.match(was[0], /日本/);
      await open(v, 'Bookmark');
      for (let i = 0; i < 4; i++) await press(v, 'Control+z');
      await v.page.keyboard.type('abc');
      assert.equal(await valueOf(v, 'Name'), 'abc', 'the focus stays in the field');
      await press(v, 'Tab');
      for (let i = 0; i < 4; i++) await press(v, 'Control+z');
      await press(v, 'Control+y');
      await calm(v);
      assert.deepEqual(await lines(v), was);
      assert.deepEqual(host.commands, []);
      await press(v, 'Escape');
    });
  });

  test('a click beside the text after a selection puts the cursor there', async (h) => {
    const many = () => X.makeDocx({ body: Array.from({ length: 80 }, (_, i) => p(t(`Line ${i}`))).join('') });
    await edit(h, many, {}, async (v) => {
      await caret(v, 'Line 40', { all: true });
      const spot = (n, side) => v.page.evaluate((n, side) => {
        const page = document.querySelector('.docx-edit-page').getBoundingClientRect();
        const line = [...document.querySelectorAll('.docx-edit-page [data-n]')].find((el) => el.textContent === n).getBoundingClientRect();
        return [side === 'in' ? page.left + 4 : page.left - 6, line.top + line.height / 2];
      }, n, side);
      const scroll = () => v.page.$eval('.docx-edit', (el) => el.scrollTop);
      for (const [n, side, letter] of [['Line 42', 'in', 'a'], ['Line 38', 'out', 'b']]) {
        await caret(v, 'Line 40', { all: true });
        const top = await scroll();
        await v.page.mouse.click(...(await spot(n, side)));
        assert.equal(await scroll(), top, 'the page does not jump');
        await v.page.keyboard.type(letter);
        await calm(v);
        assert.equal((await lines(v))[Number(n.slice(5))], letter + n, side);
      }
      // A selection made with the mouse that ends beside the text stays.
      const [x, y] = await spot('Line 44', 'in');
      const [, y2] = await spot('Line 45', 'in');
      await v.page.mouse.move(x + 130, y);
      await v.page.mouse.down();
      await v.page.mouse.move(x, y2, { steps: 4 });
      await v.page.mouse.up();
      assert.equal(await v.page.evaluate(() => getSelection().isCollapsed), false);
    });
  });

  test('tracked changes: the sign of a new paragraph stands in the line of its text', async (h) => {
    const mark = '<w:rPr><w:ins w:id="900" w:author="Ann" w:date="2026-01-01T00:00:00Z"/></w:rPr>';
    await edit(h, () => X.makeDocx({ settings: '<w:trackRevisions/>', body: p(t('One'), mark) + p(t('Two')) }), {}, async (v) => {
      const [sign, one, two] = await v.page.evaluate((sel) => [`${sel} .docx-mark`, `${sel} [data-n]`, `${sel} [data-n]:nth-of-type(2)`].map((s) => document.querySelector(s).getBoundingClientRect().height), EDITOR);
      assert.ok(Math.abs(one - two) < 2, `${one} and ${two} high`);
      assert.ok(sign > 0);
      assert.equal(await v.page.$eval(`${EDITOR} .docx-mark`, (el) => getComputedStyle(el).display), 'inline');
    });
  });

  test('link dialog: an address typed before it opens replaces the place of the link', async (h) => {
    const body = p(`<w:hyperlink w:anchor="spot">${t('go')}</w:hyperlink>`) + p(`<w:bookmarkStart w:id="5" w:name="spot"/>${t('Here')}<w:bookmarkEnd w:id="5"/>`);
    await edit(h, () => X.makeDocx({ body }), { slow: 150 }, async (v, host) => {
      await caret(v, 'go', { all: true });
      await press(v, 'Control+k');
      await v.page.keyboard.type('https://example.com');
      await v.page.waitForSelector('.docx-dialog');
      assert.equal(await valueOf(v, 'Address'), 'https://example.com');
      assert.equal(await valueOf(v, 'Or a place'), '');
      await press(v, 'Enter');
      await calm(v);
      assert.match(await xml(host, 'word/_rels/document.xml.rels'), /Target="https:\/\/example\.com"/);
      assert.ok(!(await xml(host)).includes('w:anchor'));
    });
  });
});
