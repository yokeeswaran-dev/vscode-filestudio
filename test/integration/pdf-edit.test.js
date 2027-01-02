// Editing a PDF in a real VS Code (0.2.5): real mouse and keys in the page, the real engine, VS Code's own undo, redo and
// save; the saved file is read with pdf.js, which shares no code with the engine.
'use strict';
const assert = require('node:assert/strict');
const fs = require('node:fs');
const { pathToFileURL } = require('node:url');
const vscode = require('vscode');
const h = require('./helpers');
const { gridDriver } = require('./webview-driver');
const F = require('../unit/helpers/pdf-files');

/** What pdf.js finds on a page of the file. */
async function seen(file, page = 1) {
  const lib = await import('pdfjs-dist/legacy/build/pdf.mjs');
  lib.GlobalWorkerOptions.workerSrc = pathToFileURL(require.resolve('pdfjs-dist/legacy/build/pdf.worker.mjs')).href;
  const task = lib.getDocument({ data: new Uint8Array(fs.readFileSync(file)), verbosity: 0, stopAtErrors: true });
  const doc = await task.promise;
  try {
    const all = await (await doc.getPage(page)).getAnnotations();
    const text = (a) => (a.contentsObj?.str || a.textContent?.join('\n') || '');
    return { pages: doc.numPages, fields: Object.fromEntries(all.filter((a) => a.fieldName).map((a) => [a.fieldName, a.fieldValue])), others: all.filter((a) => !a.fieldName).map((a) => [a.subtype, text(a)]) };
  } finally {
    await task.destroy();
  }
}

suite('pdf editing', () => {
  let api;
  suiteSetup(async () => {
    const ext = h.extension();
    api = ext.isActive ? ext.exports : await ext.activate();
    await h.closeAll();
  });
  teardown(() => h.closeAll());

  async function open(name, bytes = F.rich()) {
    const uri = h.fileUri(name);
    fs.writeFileSync(uri.fsPath, bytes);
    await h.openWith(uri);
    await h.waitFor(() => api.state(uri.toString()).viewReady, { timeout: 60_000, message: 'the page to be ready' });
    const t = await gridDriver(() => !!document.querySelector('.pdfViewer .page[data-loaded="true"]'));
    await t.click('.pdf-modes button', 'Edit');
    // Until every page is loaded they all have the size of the first one (the third is smaller); then the zoom changes and the fields move.
    const places = () => t.eval(() => document.querySelectorAll('.pdfViewer .page')[2].offsetWidth < document.querySelector('.pdfViewer .page').offsetWidth && JSON.stringify([...document.querySelectorAll('.pe-page, .pe-field')].map((e) => Object.values(e.getBoundingClientRect().toJSON()))));
    let before;
    await h.waitFor(async () => {
      const now = await places();
      const still = now && now !== '[]' && now === before;
      before = now;
      return still;
    }, { timeout: 30_000, interval: 250, message: 'the pages and fields to stay where they are' });
    const drawn = () => h.waitFor(() => t.eval(() => !document.querySelector('.pe-ghost, .pe-pending, .pe-curtain, .pe-layer[aria-busy]')), { message: 'the page to be drawn' });
    return { uri, file: uri.fsPath, t, drawn, state: () => api.state(uri.toString()), bytes };
  }
  const fieldBox = (t, label) => t.eval((label) => {
    const r = document.querySelector(`.pe-field [aria-label="${label}"]`).getBoundingClientRect();
    return { cx: r.left + r.width / 2, cy: r.top + r.height / 2 };
  }, label);

  test('type in a form field: dirty with the first letter; Ctrl+S from inside the field; reopen; undo and redo of VS Code', async () => {
    const { uri, file, t, drawn, state, bytes } = await open('pdf-form.pdf');
    await t.clickAt(await fieldBox(t, 'address'));
    await h.waitFor(() => t.eval(() => document.activeElement?.getAttribute('aria-label') === 'address'), { message: 'the focus in the field' });
    await t.press('A');
    await h.waitFor(() => h.isDirty(uri), { message: 'the tab to be dirty' });
    await t.type('sha Rao');
    await t.press('Control+s');
    await h.waitFor(() => !h.isDirty(uri), { message: 'the save' });
    assert.equal((await seen(file)).fields.address, 'Asha Rao');
    assert.equal(Buffer.compare(fs.readFileSync(file).subarray(0, bytes.length), bytes), 0, 'the old bytes are the start of the file');
    assert.deepEqual(fs.readFileSync(`${file}.bak`), bytes);
    await drawn();
    await t.press('Escape');
    await t.press('Control+z');
    await h.waitFor(() => h.isDirty(uri), { message: 'the undo' });
    await h.waitFor(() => t.eval(() => document.querySelector('.pe-field [aria-label="address"]').value === ''), { message: 'the old value on the page' });
    await h.redo();
    await h.waitFor(() => !state().dirty, { message: 'the redo' });
    await h.undo();
    await h.save();
    await h.waitFor(() => !h.isDirty(uri), { message: 'the second save' });
    assert.equal(Buffer.compare(fs.readFileSync(file), bytes), 0, 'undo and save gives the first bytes');
    assert.deepEqual(await t.eval(() => window.__csp), []);
  });

  test('Auto Save a second after a letter: a text box and a note stay open, every letter gets into the file', async () => {
    const config = vscode.workspace.getConfiguration('files');
    await config.update('autoSaveDelay', 300, vscode.ConfigurationTarget.Global);
    await config.update('autoSave', 'afterDelay', vscode.ConfigurationTarget.Global);
    try {
      const { uri, file, t } = await open('pdf-auto.pdf');
      const at = (x, y) => t.eval((x, y) => {
        const r = document.querySelector('.pe-page').getBoundingClientRect();
        return { cx: r.left + x * r.width, cy: r.top + y * r.width };
      }, x, y);
      const saved = async (type) => (await seen(file)).others.filter(([t]) => t === type).map(([, text]) => text);
      // Every part is typed right after the one before it is on the disk: the save came in the middle of the typing.
      const typeIn = async (type, parts) => {
        let text = '';
        for (const part of parts) {
          await t.type(part);
          text += part;
          await h.waitFor(async () => (await saved(type)).join() === text, { message: `"${text}" in the file` });
        }
        return text;
      };
      await t.click('.pe-tools button', 'Add text');
      await t.clickAt(await at(0.55, 0.2));
      await typeIn('FreeText', ['Dear Sir', ', the meeting', ' is put off', ' to Monday']);
      assert.equal(await t.eval(() => document.querySelector('.pdf-app').dataset.tool), 'select');
      await t.press('Escape');
      await t.click('.pe-tools button', 'Add note');
      await t.clickAt(await at(0.55, 0.4));
      await typeIn('Text', ['Please', ' do', ' check']);
      await t.press('Escape');
      await h.waitFor(() => !h.isDirty(uri), { message: 'the last save' });
      assert.deepEqual([await saved('FreeText'), await saved('Text')], [['Dear Sir, the meeting is put off to Monday'], ['Please do check']]);
    } finally {
      await config.update('autoSave', undefined, vscode.ConfigurationTarget.Global);
      await config.update('autoSaveDelay', undefined, vscode.ConfigurationTarget.Global);
    }
  });

  test('text box, drawing and a deleted page: save, close, open again', async () => {
    const { uri, file, t, drawn } = await open('pdf-mix.pdf');
    const at = (x, y) => t.eval((x, y) => {
      const r = document.querySelector('.pe-page').getBoundingClientRect();
      return { cx: r.left + x * r.width, cy: r.top + y * r.width };
    }, x, y);
    await t.click('.pe-tools button', 'Add text');
    await t.clickAt(await at(0.55, 0.2));
    await t.type('In VS Code');
    await t.press('Escape');
    await drawn();
    await t.click('.pe-tools button', 'Draw');
    await t.drag(await at(0.55, 0.3), await at(0.7, 0.35));
    await drawn();
    await t.press('Escape');
    await t.click('.pe-tools button', 'Pages');
    await t.need('box', '.pe-thumb canvas');
    await t.click('.pe-thumb-item', 'Page 2');
    await t.click('.pe-pages-bar button', 'Delete pages');
    await t.click('.pe-dialog-buttons button', 'Delete');
    await h.waitFor(() => t.eval(() => document.querySelectorAll('.pe-thumb-item').length === 4), { message: 'the page to be gone' });
    await drawn();
    await h.save();
    await h.waitFor(() => !h.isDirty(uri), { message: 'the save' });
    const { pages, others } = await seen(file);
    assert.equal(pages, 4);
    assert.ok(others.some(([type, text]) => type === 'FreeText' && text === 'In VS Code'), JSON.stringify(others));
    assert.ok(others.some(([type]) => type === 'Ink'));
    const saved = fs.readFileSync(file);
    await h.closeAll();
    await h.openWith(uri);
    const again = await gridDriver(() => !!document.querySelector('.pdfViewer .page[data-loaded="true"]'));
    await again.click('.pdf-modes button', 'Edit');
    await again.need('box', '.pe-annot-text');
    assert.equal(await again.eval(() => document.querySelector('.pe-annot-text').title), 'In VS Code');
    assert.equal(h.isDirty(uri), false);
    assert.equal(Buffer.compare(fs.readFileSync(file), saved), 0);
  });

  test('bookmarks with their keys, an answer, a cropped page, a new field; save; undo of VS Code', async () => {
    const { uri, file, t, drawn, bytes } = await open('pdf-part4.pdf');
    const marks = () => t.eval(() => [...document.querySelectorAll('.pdf-outline-link')].map((a) => a.textContent));
    await t.click('.pdf-toolbar button', 'Outline');
    await t.eval(() => document.querySelector('.pdf-outline-link').focus());
    await t.click('.pe-marks button', 'Add a bookmark for this place');
    await t.type('Mine');
    await t.press('Enter');
    await h.waitFor(async () => (await marks()).join() === 'First part,Mine,Last part', { message: 'the bookmark' });
    await t.press('Alt+ArrowDown');
    await h.waitFor(async () => (await marks()).join() === 'First part,Last part,Mine', { message: 'Alt+Down' });
    await t.press('Alt+ArrowRight');
    await h.waitFor(() => t.eval(() => !!document.querySelector('.pdf-outline-list .pdf-outline-list')), { message: 'Alt+Right' });
    await t.press('F2');
    await t.type('Ours');
    await t.press('Enter');
    await h.waitFor(async () => (await marks()).join() === 'First part,Last part,Ours', { message: 'F2' });
    await t.click('.pe-tools button', 'Comments');
    await t.click('.pe-comment [data-do="reply"]', 'Answer');
    await t.type('I see');
    await t.press('Control+Enter');
    await h.waitFor(() => t.eval(() => /I see/.test(document.querySelector('.pe-comment-answer')?.textContent ?? '')), { message: 'the answer' });
    await t.click('.pe-tools button', 'Make form fields');
    await t.click('.pe-menu [role^="menuitem"]', 'Check box');
    await t.clickAt(await t.eval(() => {
      const r = document.querySelector('.pe-page').getBoundingClientRect();
      return { cx: r.left + 0.8 * r.width, cy: r.top + 0.2 * r.width };
    }));
    await t.need('box', '.pe-dialog');
    await t.press('Enter');
    await t.need('box', '.pe-annot-field');
    await drawn();
    await t.press('Escape');
    await t.press('Escape');
    await t.press('c');
    await t.press('Enter');
    await t.need('box', '.pe-dialog');
    await t.type('10');
    await t.press('Enter');
    await h.waitFor(() => t.eval(() => !document.querySelector('.pe-dialog')), { message: 'the crop' });
    await drawn();
    await h.save();
    await h.waitFor(() => !h.isDirty(uri), { message: 'the save' });
    const lib = await import('pdfjs-dist/legacy/build/pdf.mjs');
    lib.GlobalWorkerOptions.workerSrc = pathToFileURL(require.resolve('pdfjs-dist/legacy/build/pdf.worker.mjs')).href; // (this test can run alone)
    const task = lib.getDocument({ data: new Uint8Array(fs.readFileSync(file)), verbosity: 0, stopAtErrors: true });
    const doc = await task.promise;
    try {
      const outline = await doc.getOutline();
      assert.deepEqual(outline.map((o) => [o.title, o.items.map((i) => i.title)]), [['First part', []], ['Last part', ['Ours']]]);
      const page = await doc.getPage(1);
      assert.ok(Math.abs(page.view[0] - 28.35) < 0.1, String(page.view));
      assert.ok((await page.getAnnotations()).some((a) => a.fieldName === 'Check 1' && a.checkBox));
      const all = (await Promise.all([1, 2].map(async (n) => (await doc.getPage(n)).getAnnotations({ intent: 'any' })))).flat();
      assert.equal(all.find((a) => a.inReplyTo)?.contentsObj.str, 'I see');
    } finally {
      await task.destroy();
    }
    for (let i = 0; i < 7; i++) await h.undo(); // add, down, right, rename, answer, field, crop
    await h.save();
    await h.waitFor(() => fs.readFileSync(file).length === bytes.length, { message: 'undo of everything' });
    assert.equal(Buffer.compare(fs.readFileSync(file), bytes), 0);
    assert.deepEqual(await t.eval(() => window.__csp), []);
  });

  test('arrow, stamp, link, a copy of a page, page numbers: save; undo of VS Code', async () => {
    const { uri, file, t, drawn } = await open('pdf-more.pdf');
    const at = (x, y) => t.eval((x, y) => {
      const r = document.querySelector('.pe-page').getBoundingClientRect();
      return { cx: r.left + x * r.width, cy: r.top + y * r.width };
    }, x, y);
    await t.click('.pe-tools button', 'Add shape');
    await t.click('.pe-menu [role^="menuitem"]', 'Arrow');
    await t.drag(await at(0.55, 0.2), await at(0.7, 0.26));
    await t.need('box', '.pe-annot-arrow');
    await drawn();
    await t.click('.pe-tools button', 'Add stamp');
    await t.click('.pe-menu [role^="menuitem"]', 'Approved');
    await t.need('box', '.pe-annot-stamp');
    await drawn();
    await t.press('Escape');
    await t.click('.pe-tools button', 'Add link');
    await t.drag(await at(0.75, 0.2), await at(0.9, 0.26));
    await t.need('box', '.pe-dialog');
    await t.type('example.org');
    await t.press('Enter');
    await t.need('box', '.pe-annot-link');
    await drawn();
    await t.click('.pe-tools button', 'Pages');
    await t.need('box', '.pe-thumb canvas');
    await t.click('.pe-thumb-item', 'Page 1');
    await t.press('Control+d');
    await h.waitFor(() => t.eval(() => document.querySelectorAll('.pe-thumb-item').length === 6), { message: 'the copy' });
    await drawn();
    await t.click('.pe-pages-bar button', 'Page numbers…');
    await t.click('.pe-dialog-buttons button', 'Add');
    await h.waitFor(() => t.eval(() => /Page 1 of 6/.test(document.querySelector('.pdfViewer .page .textLayer')?.textContent ?? '')), { message: 'the numbers' });
    await h.save();
    await h.waitFor(() => !h.isDirty(uri), { message: 'the save' });
    const { pages, others } = await seen(file);
    assert.equal(pages, 6);
    for (const type of ['Line', 'Stamp', 'Link']) assert.ok(others.some(([is]) => is === type), `${type}: ${JSON.stringify(others)}`);
    await vscode.commands.executeCommand('undo');
    await h.waitFor(() => t.eval(() => !/Page 1 of 6/.test(document.querySelector('.pdfViewer .page .textLayer')?.textContent ?? '')), { message: 'the undo' });
    assert.equal(h.isDirty(uri), true);
  });

  // VS Code stops these keys in the page and runs its own commands: only a real VS Code shows who gets them.
  test('Ctrl+Z and Ctrl+Y in the find, page and dialog fields belong to the letters; Escape leaves the page field; a dialog keeps Ctrl+F', async () => {
    const { uri, t, drawn } = await open('pdf-keys.pdf');
    const count = () => t.eval(() => document.querySelectorAll('.pe-annot').length);
    const value = (sel) => t.eval((sel) => document.querySelector(sel).value, sel);
    const is = (sel, text, message) => h.waitFor(async () => (await value(sel)) === text, { message });
    await t.click('.pe-tools button', 'Add stamp');
    await t.click('.pe-menu [role^="menuitem"]', 'Approved');
    await t.need('box', '.pe-annot-stamp');
    await drawn();
    await t.press('Escape');
    const before = await count();
    await t.press('Control+f');
    await t.type('need');
    await is('.pdf-find-input', 'need', 'the letters');
    await t.press('Control+z');
    await is('.pdf-find-input', 'nee', 'the last letter to go');
    await t.press('Control+y');
    await is('.pdf-find-input', 'need', 'the last letter to come back');
    await t.press('Escape');
    await t.click('.pdf-page-input');
    await t.type('3');
    await t.press('Control+z');
    await is('.pdf-page-input', '1', 'the old page number');
    await t.type('3');
    await t.press('Escape');
    await h.waitFor(() => t.eval(() => document.activeElement === document.querySelector('.pdf-container')), { message: 'the focus on the pages' });
    assert.equal(await value('.pdf-page-input'), '1');
    await t.click('.pe-tools button', 'Pages');
    await t.need('box', '.pe-thumb canvas');
    await t.click('.pe-pages-bar button', 'Page numbers…');
    const pages = '.pe-modal input[aria-label="Pages"]';
    const old = await value(pages);
    await t.press('Control+a');
    await t.press('7');
    await is(pages, '7', 'the letter in the dialog');
    for (const key of ['Control+f', 'F3']) await t.press(key);
    await t.press('Control+z');
    await is(pages, old, 'the old text in the dialog');
    await t.press('Escape');
    await h.waitFor(() => t.eval(() => !document.querySelector('.pe-modal')), { message: 'the dialog to close' });
    assert.equal(await count(), before, 'the stamp was not taken back');
    assert.equal(h.isDirty(uri), true);
    await t.press('Control+z');
    await h.waitFor(async () => (await count()) === before - 1, { message: 'the undo of the stamp' });
  });

  test('Ctrl+Z after a page number was typed and something was drawn takes back the drawing', async () => {
    const { file, t, drawn, state, bytes } = await open('pdf-focus.pdf');
    const inks = () => t.eval(() => document.querySelectorAll('.pe-annot-ink').length);
    await t.click('.pdf-page-input');
    await t.press('1');
    await t.press('Enter');
    await t.click('.pe-tools button', 'Draw');
    const at = (x, y) => t.eval((x, y) => {
      const r = document.querySelector('.pe-page').getBoundingClientRect();
      return { cx: r.left + x * r.width, cy: r.top + y * r.width };
    }, x, y);
    await t.drag(await at(0.55, 0.2), await at(0.7, 0.25));
    await h.waitFor(async () => (await inks()) === 1, { message: 'the drawing' });
    await drawn();
    await t.press('Control+z');
    await h.waitFor(async () => (await inks()) === 0, { message: 'the undo' });
    await t.press('Control+y');
    await h.waitFor(async () => (await inks()) === 1, { message: 'the redo' });
    await drawn();
    await t.press('Control+z');
    await h.waitFor(async () => (await inks()) === 0, { message: 'the second undo' });
    await h.waitFor(() => !state().dirty, { message: 'the file to be as it was' });
    assert.equal(Buffer.compare(fs.readFileSync(file), bytes), 0);
  });

  test('the real clipboard: text of the pages, text box, note, find field, bookmark', async () => {
    const { t, drawn } = await open('pdf-clip.pdf');
    const at = (x, y) => t.eval((x, y) => {
      const r = document.querySelector('.pe-page').getBoundingClientRect();
      return { cx: r.left + x * r.width, cy: r.top + y * r.width };
    }, x, y);
    const copied = (test, message) => h.waitFor(async () => test((await vscode.env.clipboard.readText()).replace(/\r/g, '')), { message });
    const active = (text) => h.waitFor(() => t.eval((text) => document.activeElement?.value === text, text), { message: `"${text}" in the field` });
    await t.clickAt(await at(0.9, 1));
    await t.press('Control+a');
    await t.press('Control+c');
    await copied((text) => text.startsWith('Page 1 needle\n') && !/read-only/.test(text), 'the text of the pages and nothing else');
    await vscode.env.clipboard.writeText('from outside');
    for (const [tool, y] of [['Add text', 0.2], ['Add note', 0.4]]) {
      await t.click('.pe-tools button', tool);
      await t.clickAt(await at(0.55, y));
      await t.press('Control+v');
      await active('from outside');
      await t.press('Control+a');
      await t.press('Control+x');
      await active('');
      await t.press('Shift+Insert');
      await active('from outside');
      await t.press('Escape');
      await drawn();
    }
    await t.press('Control+f');
    await t.press('Control+v');
    await active('from outside');
    await t.press('Escape');
    await t.click('.pdf-toolbar button', 'Outline');
    await t.eval(() => document.querySelector('.pdf-outline-link').focus());
    await t.press('F2');
    await t.press('Control+v');
    await active('from outside');
    await t.press('Enter');
    await h.waitFor(() => t.eval(() => document.querySelector('.pdf-outline-link')?.textContent === 'from outside'), { message: 'the bookmark' });
  });
});
