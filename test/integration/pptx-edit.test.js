// The PowerPoint editor in a REAL VS Code (0.2.5): real mouse and key presses, VS Code's own undo and save, close and open
// again. What each tool does in detail: test/webview/pptx-edit.webview.test.js and test/unit/pptx-edit.test.js.
'use strict';
const assert = require('node:assert/strict');
const fs = require('node:fs');
const JSZip = require('jszip');
const vscode = require('vscode');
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
    v.pick = (id) => h.waitFor(async () => {
      await v.clickAt(await v.middle(id));
      return v.eval((id) => !!document.querySelector(`.pptx-overlay .pptx-sel[data-id="${id}"]`), id);
    }, { message: `object ${id} to be selected` });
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

  const all = (v, sel) => v.eval((sel) => document.querySelectorAll(sel).length, sel);
  const stepEnd = () => new Promise((resolve) => setTimeout(resolve, 700)); // what is typed without a pause is one undo step
  const caretIn = (v, sel) => h.waitFor(() => v.eval((sel) => !!document.activeElement?.closest(sel), sel), { message: `the caret in ${sel}` });
  /** (A click while the notes of another slide come is for nothing.) */
  const intoNotes = (v) => h.waitFor(async () => {
    await v.click('.pptx-notes-body');
    await new Promise((resolve) => setTimeout(resolve, 300));
    return v.eval(() => !!document.activeElement?.closest('.pptx-notes .pptx-editor'));
  }, { message: 'the caret in the notes' });

  test('the keys are for what has the focus: slide strip, notes, find bar, page number, table cell, the object behind a closed menu', async () => {
    const v = await show('zz-keys.pptx');
    await v.mode('edit');
    const value = (sel) => v.eval((sel) => document.querySelector(sel).value, sel);
    // Slide strip.
    await v.pick('3');
    await v.click('.pptx-thumb');
    await v.press('Control+a');
    await h.waitFor(async () => (await all(v, '.pptx-thumb[aria-selected="true"]')) === 8, { message: 'all slides to be selected' });
    await v.click('.pptx-thumb');
    await v.press('Control+d');
    await h.waitFor(async () => (await value('.pptx-page-input')) === '2', { message: 'the copied slide' });
    await v.press('Delete');
    await h.waitFor(() => v.eval(() => document.querySelector('.pptx-page-total').textContent === 'of 8'), { message: 'the copy to be gone' });
    await v.click('.pptx-thumb');
    await h.waitFor(() => v.eval(() => !!document.querySelector('.pptx-frame [data-shape="3"]')), { message: 'slide 1' });
    // Notes: their own undo and "select all".
    await intoNotes(v);
    const notes = () => v.eval(() => document.querySelector('.pptx-notes .pptx-editor').innerText.trim());
    await v.press('Control+a');
    await v.type('one two');
    await h.waitFor(async () => (await notes()) === 'one two', { message: 'the typed notes' });
    await stepEnd();
    await v.press('Control+a');
    await v.press('Delete');
    await h.waitFor(async () => (await notes()) === '', { message: 'empty notes' });
    await v.press('Control+z');
    await h.waitFor(async () => (await notes()) === 'one two', { message: 'the notes to be back' });
    assert.ok(await v.eval(() => !!document.querySelector('.pptx-frame [data-shape="3"]')), 'no object is deleted');
    // Find bar: its own field keeps the keys.
    await v.press('Control+f');
    await caretIn(v, '.pptx-find');
    await v.type('abc');
    await v.press('Control+a');
    await v.press('Delete');
    await h.waitFor(async () => (await value('.pptx-find input')) === '', { message: 'an empty field' });
    await v.press('Control+z');
    await h.waitFor(async () => (await value('.pptx-find input')) === 'abc', { message: 'the field as before' });
    assert.equal(await notes(), 'one two');
    await v.press('Escape');
    await h.waitFor(async () => (await all(v, '.pptx-find')) === 0, { message: 'the find bar to close' });
    // Page number.
    await v.click('.pptx-page-input');
    await v.press('Control+a');
    await v.type('7');
    await v.press('Control+z');
    await h.waitFor(async () => (await value('.pptx-page-input')) === '1', { message: 'the page number as before' });
    assert.equal(await notes(), 'one two');
    await v.press('Escape');
    // Behind a closed menu the keys are for the object again.
    await v.pick('3');
    await v.clickAt(await v.middle('3'), { button: 'right' });
    await h.waitFor(async () => (await all(v, '.pptx-menu')) > 0, { message: 'the menu' });
    await v.press('Escape');
    await h.waitFor(async () => (await all(v, '.pptx-menu')) === 0, { message: 'the menu to close' });
    await v.press('Delete');
    await h.waitFor(() => v.eval(() => !document.querySelector('.pptx-frame [data-shape="3"]')), { message: 'the object to be deleted' });
    await v.press('Control+z');
    await h.waitFor(() => v.eval(() => !!document.querySelector('.pptx-frame [data-shape="3"]')), { message: 'the object to be back' });
    // Table cells: letters, Tab and Ctrl+Z without a pause.
    await v.click('.pptx-tool-shapes');
    await v.click('.pptx-menu [role^="menuitem"]', 'Table…');
    await caretIn(v, '.pptx-dialog');
    await v.press('Enter');
    await h.waitFor(async () => (await all(v, '.pptx-stage .pptx-table td')) > 0, { message: 'the table' });
    await v.press('Enter');
    await v.type('one');
    await v.press('Tab');
    await v.type('two');
    const cells = () => v.eval(() => [...document.querySelectorAll('.pptx-stage .pptx-table td')].slice(0, 2).map((x) => x.innerText.trim()).join('|'));
    await h.waitFor(async () => (await cells()) === 'one|two', { message: 'the two cells' });
    await stepEnd();
    await v.press('Control+a');
    await v.press('Delete');
    await h.waitFor(async () => (await cells()) === 'one|', { message: 'only the text of the second cell to go' });
    await v.press('Control+z');
    await h.waitFor(async () => (await cells()) === 'one|two', { message: 'the text of the second cell to be back' });
  });

  test('a comment with Ctrl+Alt+M: its field has the keys, the save has the comment, the Preview shows it', async () => {
    let v = await show('zz-comment.pptx');
    const { uri } = v;
    await v.mode('edit');
    await v.pick('2');
    await v.press('Control+Alt+m');
    await caretIn(v, '.pptx-dialog textarea');
    await v.type('wrong');
    await v.press('Control+a');
    await v.press('Delete');
    await v.type('Is it final');
    await v.press('Control+Enter');
    await h.waitFor(async () => (await all(v, '.pptx-comments .docx-comment-card')) === 1, { message: 'the comment in the panel' });
    assert.ok(await v.eval(() => !!document.querySelector('.pptx-frame [data-shape="2"]')), 'the object is still there');
    await v.press('Control+s');
    await h.waitFor(() => !h.isDirty(uri), { message: 'the save' });
    assert.match(await (await JSZip.loadAsync(h.readBytes(uri))).file('ppt/comments/comment1.xml').async('string'), /<p:text>Is it final<\/p:text>/);
    await h.closeAll();
    v = await show('', uri);
    await v.click('.pptx-comments-btn');
    await h.waitFor(() => v.eval(() => document.querySelector('.pptx-comments .docx-comment-text')?.textContent === 'Is it final'), { message: 'the comment in the Preview' });
  });

  test('the clipboard keys: an object after text in the notes was selected, a text that is opening', async () => {
    const v = await show('zz-clip-focus.pptx');
    await v.mode('edit');
    const notes = () => v.eval(() => document.querySelector('.pptx-notes .pptx-editor, .pptx-notes-body').innerText.trim());
    await intoNotes(v);
    await v.press('Control+a');
    await v.type('zz notes');
    await v.press('Control+a');
    await h.waitFor(async () => (await notes()) === 'zz notes', { message: 'the notes' });
    await v.pick('3');
    const shapes = () => all(v, '.pptx-frame [data-shape]');
    const before = await shapes();
    await v.press('Shift+Delete');
    await h.waitFor(async () => (await shapes()) === before - 1, { message: 'the object to be cut' });
    await v.press('Shift+Insert');
    await h.waitFor(async () => (await shapes()) === before, { message: 'the object to be pasted' });
    await v.press('Control+c');
    await v.press('Control+v');
    await h.waitFor(async () => (await shapes()) === before + 1, { message: 'a second one' });
    assert.equal(await notes(), 'zz notes');
    // Text: cut from the title, pasted into it while it is opening again.
    await v.openText('2');
    await v.press('Control+a');
    await v.press('Control+x');
    await v.become('');
    await v.press('Control+z');
    await v.become('FileStudio Sample Presentation');
    await v.press('Escape');
    await v.press('F2');
    await v.press('Control+v');
    await v.become('FileStudio Sample PresentationFileStudio Sample Presentation');
    await v.type('!');
    await v.become('FileStudio Sample PresentationFileStudio Sample Presentation!');
    assert.equal(await shapes(), before + 1);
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
    // Zen Mode of the user stays on.
    await vscode.commands.executeCommand('workbench.action.toggleZenMode');
    try {
      await h.waitFor(async () => (await width()) > before, { message: 'Zen Mode' });
      await new Promise((resolve) => setTimeout(resolve, 1500)); // the window changes in steps
      const zen = await v.eval(() => [innerWidth, innerHeight]);
      await v.clickAt(await v.middle('2'));
      await v.press('F5');
      await h.waitFor(() => v.eval(() => !!document.querySelector('.pptx-show-count') && document.hasFocus() && !!document.activeElement?.closest('.pptx-show')), { message: 'the show' });
      await new Promise((resolve) => setTimeout(resolve, 2500)); // a shorter show cannot tell
      await v.press('Escape');
      await count('');
      await new Promise((resolve) => setTimeout(resolve, 1500));
      assert.deepEqual(await v.eval(() => [innerWidth, innerHeight]), zen);
    } finally {
      if ((await width()) > before) await vscode.commands.executeCommand('workbench.action.toggleZenMode');
    }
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
