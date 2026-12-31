// The Word editor in a REAL VS Code (0.2.5): real key presses, VS Code's own undo and save, close and open again. What each
// tool does in detail: test/webview/docx-edit.webview.test.js and test/unit/docx-edit.test.js.
'use strict';
const assert = require('node:assert/strict');
const fs = require('node:fs');
const JSZip = require('jszip');
const h = require('./helpers');
const { gridDriver } = require('./webview-driver');
const { makeDocx, p, t } = require('../docx-fixtures');

suite('Word editor (0.2.5, real VS Code)', () => {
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

  async function show(uri) {
    await h.openWith(uri);
    await h.waitFor(() => api.state(uri.toString()).viewReady, { timeout: 60_000, message: 'the page to be ready' });
    const v = await gridDriver(() => !!document.querySelector('.docx-app'));
    v.mode = async (mode) => {
      await v.eval((m) => document.querySelector(`.docx-mode-btn[data-mode="${m}"]`).click(), mode);
      const sel = mode === 'edit' ? '.docx-edit-page .docx-part' : '.docx-view:not(.docx-edit) .docx-page';
      await h.waitFor(() => v.eval((s) => !!document.querySelector(s)?.offsetParent, sel), { timeout: 30_000, message: `the ${mode} view` });
    };
    v.lines = () => v.eval(() => [...document.querySelectorAll('.docx-edit-page [data-n]')].map((el) => el.textContent));
    /** A click behind the last letter of a paragraph (from 1). */
    v.endOf = async (line) => {
      const at = await v.eval((n) => {
        const r = document.createRange();
        r.selectNodeContents(document.querySelectorAll('.docx-edit-page [data-n]')[n - 1]);
        const b = r.getBoundingClientRect();
        return { cx: b.right + 6, cy: b.top + b.height / 2 };
      }, line);
      await v.clickAt(at);
      await h.waitFor(() => v.eval(() => document.activeElement?.classList.contains('docx-part')), { message: 'the focus in the text' });
    };
    v.become = async (want) => {
      await h.waitFor(async () => JSON.stringify(await v.lines()) === JSON.stringify(want), { message: `the lines ${JSON.stringify(want)}` }).catch(async (err) => {
        assert.deepEqual(await v.lines(), want, err.message);
      });
    };
    return v;
  }
  const xml = async (uri) => (await JSZip.loadAsync(h.readBytes(uri))).file('word/document.xml').async('string');

  test('type, format, undo, Ctrl+S, close, open again: the file, the .bak and the Preview are right', async () => {
    const bytes = Buffer.from(await makeDocx({ body: p(t('Hello world')) + p(t('Second line')) }));
    const uri = h.writeBytes('zz-letter.docx', bytes);
    files.push(uri);
    let v = await show(uri);
    await v.mode('edit');
    await v.endOf(1);
    await v.type(' again');
    await v.press('Enter');
    await v.press('Control+b');
    await v.type('New');
    await v.become(['Hello world again', 'New', 'Second line']);
    await h.waitFor(() => h.isDirty(uri), { message: 'the tab to be dirty' });
    assert.deepEqual(h.readBytes(uri), bytes, 'nothing is written before the save');
    await v.press('Control+z');
    await v.press('Control+z'); // (the first letter with its new format is one step, the rest of the word the next)
    await v.become(['Hello world again', '', 'Second line']);
    await v.press('Control+y');
    await v.press('Control+y');
    await v.become(['Hello world again', 'New', 'Second line']);
    await v.press('Control+s');
    await h.waitFor(() => !h.isDirty(uri), { message: 'the save' });
    const saved = await xml(uri);
    assert.match(saved, /Hello world again</);
    assert.match(saved, /<w:b\/>(?:<w:bCs\/>)?<\/w:rPr><w:t[^>]*>New</);
    assert.deepEqual(fs.readFileSync(`${uri.fsPath}.bak`), bytes);
    await h.closeAll();
    v = await show(uri);
    await v.mode('preview');
    assert.match(await v.eval(() => document.querySelector('.docx-page').textContent), /Hello world againNewSecond line/);
    await v.mode('edit');
    await v.become(['Hello world again', 'New', 'Second line']);
  });

  test('the keys of superscript, case, format painter and comment work in VS Code', async () => {
    const uri = h.writeBytes('zz-keys.docx', Buffer.from(await makeDocx({ bare: true, body: p(t('Model', '<w:b/>')) + p(t('some word')) })));
    files.push(uri);
    const v = await show(uri);
    await v.mode('edit');
    await v.endOf(1);
    await v.press('Control+Alt+c');
    await v.endOf(2);
    const html = (re) => h.waitFor(async () => re.test(await v.eval(() => document.querySelectorAll('.docx-edit-page [data-n]')[1].innerHTML)), { message: String(re) });
    await v.press('Control+Alt+v');
    await html(/some <strong>word<\/strong>/);
    await v.press('Shift+F3');
    await html(/<strong>Word<\/strong>/);
    await v.press('Shift+Home');
    await v.press('Control+.');
    await html(/<sup>/);
    await v.press('Control+,');
    await html(/<sub>/);
    await v.press('Control+Alt+m');
    await h.waitFor(() => v.eval(() => document.activeElement?.tagName === 'TEXTAREA'), { message: 'the comment dialog' });
    await v.type('Note');
    await v.press('Control+Enter');
    await h.waitFor(() => v.eval(() => document.querySelector('.docx-comment-text')?.textContent === 'Note'), { message: 'the comment' });
    await v.press('Control+s');
    await h.waitFor(() => !h.isDirty(uri), { message: 'the save' });
    assert.match(await xml(uri), /<w:commentReference w:id="0"\/>/);
  });

  test('a save right after the last letter holds it, and an undone letter is not in the file', async () => {
    const uri = h.writeBytes('zz-fast.docx', Buffer.from(await makeDocx({ body: p(t('One')) })));
    files.push(uri);
    const v = await show(uri);
    await v.mode('edit');
    await v.endOf(1);
    await v.type('23');
    await h.save();
    await h.waitFor(async () => />One23</.test(await xml(uri)), { message: 'the typed text in the file' });
    await v.type('x');
    await h.waitFor(() => h.isDirty(uri), { message: 'the tab to be dirty' });
    await v.press('Control+z');
    await v.become(['One23']);
    await h.save();
    assert.match(await xml(uri), />One23</);
  });

  test('looking at a Word file in Edit writes nothing', async () => {
    const uri = h.copyFile('sample.docx', 'zz-look.docx');
    files.push(uri);
    const bytes = h.readBytes(uri);
    const v = await show(uri);
    await v.mode('edit');
    await v.endOf(1);
    await v.mode('preview');
    await h.save();
    assert.equal(h.isDirty(uri), false);
    assert.deepEqual(h.readBytes(uri), bytes);
    assert.equal(fs.existsSync(`${uri.fsPath}.bak`), false);
  });
});
