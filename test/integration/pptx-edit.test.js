// The PowerPoint editor in a REAL VS Code (0.2.5): real mouse and key presses, VS Code's own undo and save, close and open
// again. What each tool does in detail: test/webview/pptx-edit.webview.test.js and test/unit/pptx-edit.test.js.
'use strict';
const assert = require('node:assert/strict');
const fs = require('node:fs');
const JSZip = require('jszip');
const h = require('./helpers');
const { gridDriver } = require('./webview-driver');

suite('PowerPoint editor (0.2.5, real VS Code)', () => {
  let api;
  let files = [];
  suiteSetup(async () => {
    const ext = h.extension();
    api = ext.isActive ? ext.exports : await ext.activate();
    await h.closeAll();
  });
  teardown(async () => {
    await h.closeAll();
    for (const uri of files) {
      h.deleteFile(uri);
      fs.rmSync(`${uri.fsPath}.bak`, { force: true });
    }
    files = [];
  });

  async function show(name, source) {
    const uri = source ?? h.copyFile('sample.pptx', name);
    if (!source) files.push(uri);
    await h.openWith(uri);
    await h.waitFor(() => api.state(uri.toString()).viewReady, { timeout: 60_000, message: 'the page to be ready' });
    const v = await gridDriver(() => !!document.querySelector('.pptx-app'));
    v.uri = uri;
    v.mode = async (mode) => {
      await v.eval((m) => document.querySelector(`.pptx-mode-btn[data-mode="${m}"]`).click(), mode);
      await h.waitFor(() => v.eval((m) => !!document.querySelector('.pptx-editing') === (m === 'edit') && !!document.querySelector('.pptx-frame [data-shape="2"]'), mode), { timeout: 30_000, message: `the ${mode} view` });
    };
    v.title = () => v.eval(() => [...document.querySelectorAll('.pptx-frame [data-shape="2"] p')].map((p) => p.textContent).join('|'));
    v.middle = (id) => v.eval((id) => {
      const r = document.querySelector(`.pptx-frame [data-shape="${id}"]`).getBoundingClientRect();
      return { cx: r.x + r.width / 2, cy: r.y + r.height / 2 };
    }, id);
    /** Selects the shape and opens its text. (Not a click after a click: each one starts the opening again.) */
    v.openText = async (id) => {
      await h.waitFor(async () => {
        await v.clickAt(await v.middle(id));
        return v.eval((id) => !!document.querySelector(`.pptx-overlay .pptx-sel[data-id="${id}"]`), id);
      }, { message: 'the object to be selected' });
      await v.press('F2');
      await h.waitFor(() => v.eval((id) => !!document.querySelector(`.pptx-frame [data-shape="${id}"] .pptx-editor`), id), { message: 'the text to open' });
    };
    v.become = (want) => h.waitFor(async () => (await v.title()) === want, { message: `the title "${want}"` }).catch(async (err) => assert.equal(await v.title(), want, err.message));
    return v;
  }
  const xml = async (uri) => (await JSZip.loadAsync(h.readBytes(uri))).file('ppt/slides/slide1.xml').async('string');

  test('type, format, undo, Ctrl+S, close, open again: the file, the .bak and the Preview are right', async () => {
    let v = await show('zz-deck.pptx');
    const { uri } = v;
    const bytes = h.readBytes(uri);
    await v.mode('edit');
    await v.openText('2');
    await v.press('End');
    await v.type(' again');
    await v.become('FileStudio Sample Presentation again');
    await h.waitFor(() => h.isDirty(uri), { message: 'the tab to be dirty' });
    assert.deepEqual(h.readBytes(uri), bytes, 'nothing is written before the save');
    await v.press('Control+z');
    await v.become('FileStudio Sample Presentation');
    await v.press('Control+y');
    await v.become('FileStudio Sample Presentation again');
    await v.press('Control+a');
    await v.press('Control+b');
    await v.press('Control+s');
    await h.waitFor(() => !h.isDirty(uri), { message: 'the save' });
    const saved = await xml(uri);
    assert.match(saved, /<a:rPr[^>]* b="1"[^>]*>(?:(?!<a:t>).)*<a:t>FileStudio Sample Presentation again</s);
    assert.deepEqual(fs.readFileSync(`${uri.fsPath}.bak`), bytes);
    await h.closeAll();
    v = await show('', uri);
    await v.become('FileStudio Sample Presentation again');
    await v.mode('edit');
    await v.openText('2');
    assert.equal(await v.eval(() => document.querySelector('.pptx-tool-bold').getAttribute('aria-pressed')), 'true');
  });

  test('a save right after the last letter holds it; Delete and the arrow keys are for the object, not for VS Code', async () => {
    const v = await show('zz-fast.pptx');
    const { uri } = v;
    await v.mode('edit');
    await v.openText('2');
    await v.press('End');
    await v.type('23');
    await v.press('Control+s');
    await h.waitFor(async () => />FileStudio Sample Presentation23</.test(await xml(uri)), { message: 'the typed text in the file' });
    await v.press('Escape');
    await v.press('ArrowRight');
    await v.press('Control+s');
    await h.waitFor(async () => /<p:ph type="ctrTitle"\/><\/p:nvPr><\/p:nvSpPr><p:spPr><a:xfrm>/.test(await xml(uri)), { message: 'the moved title in the file' });
    await v.press('Delete');
    await h.waitFor(async () => !(await v.eval(() => !!document.querySelector('.pptx-frame [data-shape="2"]'))), { message: 'the title to be gone' });
    await h.undo();
    await h.waitFor(() => v.eval(() => !!document.querySelector('.pptx-frame [data-shape="2"]')), { message: 'the title to be back' });
  });

  test('Ctrl+X on one slide, Ctrl+V on another; Ctrl+G and Ctrl+Shift+G are for the objects, not for VS Code', async () => {
    const v = await show('zz-clip.pptx');
    const { uri } = v;
    await v.mode('edit');
    const pick = async (id) => {
      await h.waitFor(async () => {
        await v.clickAt(await v.middle(id));
        return v.eval((id) => !!document.querySelector(`.pptx-overlay .pptx-sel[data-id="${id}"]`), id);
      }, { message: 'the object to be selected' });
    };
    const slideNo = async (n) => {
      await v.clickAt(await v.eval((n) => {
        const r = document.querySelectorAll('.pptx-thumb')[n - 1].getBoundingClientRect();
        return { cx: r.x + r.width / 2, cy: r.y + r.height / 2 };
      }, n));
      await h.waitFor(() => v.eval((n) => document.querySelector('.pptx-page-input').value === String(n), n), { message: `slide ${n}` });
      await h.waitFor(() => v.eval((n) => new RegExp(['Bullets', 'Preset'][n - 2]).test(document.querySelector('.pptx-frame').textContent), n), { message: `slide ${n} to be drawn` });
    };
    await pick('3');
    await v.press('Control+x');
    await h.waitFor(() => v.eval(() => !document.querySelector('.pptx-frame [data-shape="3"]')), { message: 'the subtitle to be cut' });
    await slideNo(2);
    const count = () => v.eval(() => document.querySelectorAll('.pptx-overlay .pptx-sel').length);
    await v.press('Control+v');
    await h.waitFor(async () => (await count()) === 1, { message: 'the pasted subtitle' });
    await v.press('Control+c');
    await v.press('Control+v');
    await h.waitFor(() => v.eval(() => document.querySelectorAll('.pptx-frame [data-shape]').length === 4), { message: 'the second copy' });
    await h.save();
    const slide = async (n) => (await JSZip.loadAsync(h.readBytes(uri))).file(`ppt/slides/slide${n}.xml`).async('string');
    await h.waitFor(async () => (await slide(2)).split('<p:sp>').length === 5 && (await slide(1)).split('<p:sp>').length === 2, { message: 'the saved slides' });
    await slideNo(3);
    await pick('2');
    await v.press('Delete');
    await v.press('Control+a');
    await h.waitFor(async () => (await count()) === 19, { message: 'all shapes of slide 3' });
    await v.press('Control+g');
    await h.waitFor(async () => (await count()) === 1, { message: 'the group' });
    await v.press('Control+Shift+g');
    await h.waitFor(async () => (await count()) === 19, { message: 'the shapes again' });
  });

  test('the slide show fills the window in Zen Mode, keys go through it, Escape gives the window back', async () => {
    const v = await show('zz-show.pptx');
    const { uri } = v;
    const width = () => v.eval(() => innerWidth);
    const before = await width();
    await v.clickAt(await v.middle('2'));
    await v.press('F5');
    const count = (want) => h.waitFor(() => v.eval((want) => (document.querySelector('.pptx-show-count')?.textContent ?? '') === want, want), { message: `the show at "${want}"` });
    await count('1 / 8');
    await h.waitFor(async () => (await width()) > before, { message: 'Zen Mode to give more room' });
    // (VS Code takes the focus for a moment while it changes the window.)
    await h.waitFor(() => v.eval(() => document.hasFocus() && !!document.activeElement?.closest('.pptx-show')), { message: 'the show to have the keys' });
    await v.press('ArrowRight');
    await count('2 / 8');
    await v.press('End');
    await count('8 / 8');
    await v.press('Escape');
    await count('');
    await h.waitFor(async () => (await width()) === before, { message: 'the window to be as before' });
    assert.equal(h.isDirty(uri), false);
  });

  test('looking at a presentation in Edit writes nothing', async () => {
    const v = await show('zz-look.pptx');
    const { uri } = v;
    const bytes = h.readBytes(uri);
    await v.mode('edit');
    await v.openText('2');
    await v.mode('preview');
    await h.save();
    assert.equal(h.isDirty(uri), false);
    assert.deepEqual(h.readBytes(uri), bytes);
    assert.equal(fs.existsSync(`${uri.fsPath}.bak`), false);
  });
});
