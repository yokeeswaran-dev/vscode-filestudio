// The shared edit and save path of docx, pptx and pdf (0.2.5) in a real VS Code, with the demo engines of test/host: view
// without a write, edit, VS Code's undo / redo, save, .bak, Save As by copy, revert, and a change on disk.
'use strict';
const assert = require('node:assert/strict');
const fs = require('node:fs');
const JSZip = require('jszip');
const h = require('./helpers');
const { demoEngines } = require('../host/demo-engines');

const FORMATS = ['docx', 'pptx', 'pdf'];
let api;
let demo;
let id = 90000;
const opOf = (format, text) => (format === 'pdf' ? { kind: 'note', text } : { kind: 'setText', index: 0, text });

async function hasText(format, file, text) {
  const bytes = fs.readFileSync(file);
  if (format === 'pdf') return bytes.toString('latin1').includes(Buffer.from(text).toString('hex'));
  const part = format === 'docx' ? 'word/document.xml' : 'ppt/slides/slide1.xml';
  return (await (await JSZip.loadAsync(bytes)).file(part).async('string')).includes(`>${text}<`);
}

async function open(format, name) {
  const uri = h.copyFile(`sample.${format}`, name);
  await h.openWith(uri);
  const key = uri.toString();
  const state = () => api.state(key);
  await h.waitFor(() => state().viewReady, { timeout: 60_000, message: 'the page to be ready' });
  return { format, uri, key, state, file: uri.fsPath, original: fs.readFileSync(uri.fsPath) };
}

async function edit(doc, text) {
  const base = doc.state().version;
  const messages = await api.post(doc.key, { type: 'edit', editId: ++id, baseVersion: base, intent: { kind: `${doc.format}Edit`, op: opOf(doc.format, text) } });
  return messages.find((m) => m.type === 'editResult');
}

suite('engine documents', () => {
  suiteSetup(async () => {
    const ext = h.extension();
    api = ext.isActive ? ext.exports : await ext.activate();
    await h.closeAll();
  });
  setup(() => {
    demo = demoEngines();
  });
  teardown(async () => {
    await h.closeAll();
    for (const f of FORMATS) api.setEngine(f, undefined);
  });

  for (const format of FORMATS) {
    test(`${format}: only viewed: never dirty, never written`, async () => {
      api.setEngine(format, null);
      const doc = await open(format, `engine-view.${format}`);
      const { mtimeMs } = fs.statSync(doc.file);
      await h.save();
      assert.equal(h.isDirty(doc.uri), false);
      assert.equal(fs.statSync(doc.file).mtimeMs, mtimeMs);
      assert.deepEqual(fs.readFileSync(doc.file), doc.original);
      assert.equal(fs.existsSync(`${doc.file}.bak`), false);
    });

    test(`${format}: edit, undo, redo, save, revert, change on disk`, async () => {
      api.setEngine(format, demo[format]);
      const doc = await open(format, `engine-edit.${format}`);
      const started = await api.post(doc.key, { type: 'startEdit' });
      assert.equal(started.find((m) => m.type === 'editModel')?.error, undefined);
      assert.equal((await edit(doc, 'Typed in VS Code')).accepted, true);
      await h.waitFor(() => h.isDirty(doc.uri), { message: 'the tab to be dirty' });
      assert.deepEqual(fs.readFileSync(doc.file), doc.original);
      await h.undo();
      await h.waitFor(() => !doc.state().dirty, { message: 'the undo' });
      await h.redo();
      await h.waitFor(() => doc.state().dirty, { message: 'the redo' });
      await h.save();
      await h.waitFor(() => !h.isDirty(doc.uri), { message: 'the tab to be clean after the save' });
      assert.equal(await hasText(format, doc.file, 'Typed in VS Code'), true);
      assert.deepEqual(fs.readFileSync(`${doc.file}.bak`), doc.original);

      const saved = fs.readFileSync(doc.file);
      assert.equal((await edit(doc, 'Dropped')).accepted, true);
      await h.waitFor(() => h.isDirty(doc.uri), { message: 'the tab to be dirty again' });
      await h.revert();
      await h.waitFor(() => !doc.state().dirty && !h.isDirty(doc.uri), { message: 'the revert' });
      assert.deepEqual(fs.readFileSync(doc.file), saved);

      const { generation } = doc.state();
      fs.writeFileSync(doc.file, doc.original);
      await h.waitFor(() => doc.state().generation > generation, { timeout: 30_000, message: 'the reload after a change on disk' });
      assert.equal(h.isDirty(doc.uri), false);
      await h.waitFor(async () => (await edit(doc, 'Once more')).accepted, { message: 'an edit after the reload' });
      await h.save();
      await h.waitFor(async () => !doc.state().dirty && (await hasText(format, doc.file, 'Once more')), { message: 'the last save' });
    });

    test(`${format}: hot exit backup is written while the file on disk stays as it was`, async () => {
      api.setEngine(format, demo[format]);
      const doc = await open(format, `engine-backup.${format}`);
      await api.post(doc.key, { type: 'startEdit' });
      assert.equal((await edit(doc, 'For the backup')).accepted, true);
      const backups = () => {
        const found = [];
        const walk = (dir) => {
          for (const e of fs.readdirSync(dir, { withFileTypes: true })) {
            const p = require('node:path').join(dir, e.name);
            if (e.isDirectory()) walk(p);
            else if (e.name.endsWith('.json')) found.push(p.slice(0, -5));
          }
        };
        try {
          walk(require('node:path').join(process.env.FS_IT_USER_DATA_DIR, 'User', 'workspaceStorage'));
        } catch {
          // The folder comes with the first backup.
        }
        return found;
      };
      await h.waitFor(
        async () => {
          for (const file of backups()) if (fs.existsSync(file) && (await hasText(format, file, 'For the backup').catch(() => false))) return true;
          return false;
        },
        { timeout: 30_000, message: 'the hot exit backup' },
      );
      assert.deepEqual(fs.readFileSync(doc.file), doc.original);
      assert.equal(h.isDirty(doc.uri), true);
    });
  }
});
