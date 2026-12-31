// EngineDocument + EngineEditorProvider (0.2.5): the one edit and save path of docx, pptx and pdf, with the demo engines of
// demo-engines.js: files that are only viewed, edit answers and the stale rule, undo / redo, save, .bak, Save As, revert,
// change on disk, read-only, settings, hot exit, drafts, previews of an edited document, and the checks before a write.
'use strict';
const { test, beforeEach, afterEach } = require('node:test');
const assert = require('node:assert/strict');
const fs = require('node:fs');
const fsp = require('node:fs/promises');
const path = require('node:path');
const JSZip = require('jszip');
const { vscode, T, host, tmp, extensionUri, token, tick, waitFor, callsOf } = require('./load-host');
const { demoEngines, zipTools } = require('./demo-engines');

zipTools(); // bundled now: it can take seconds on a busy PC, longer than a test waits for an answer

const api = host.createTestApi();
const SAMPLES = path.join(__dirname, '..', 'samples');
const PROVIDERS = { docx: 'DocxViewerProvider', pptx: 'PptxViewerProvider', pdf: 'PdfViewerProvider' };
const FORMATS = Object.keys(PROVIDERS);
let demo;
const open = [];

beforeEach(() => {
  T.reset();
  demo = demoEngines();
  for (const f of FORMATS) api.setEngine(f, demo[f]);
  host.engineHooks.previewDelayMs = 20;
});
afterEach(() => {
  for (const doc of open.splice(0)) doc.dispose();
  for (const f of FORMATS) api.setEngine(f, undefined);
  host.sheetSaveHooks.fs = fsp;
  delete host.sheetSaveHooks.afterVerify;
});

let n = 0;
const opOf = (format, text) => (format === 'pdf' ? { kind: 'note', text } : { kind: 'setText', index: 0, text });

/** Opens a copy of the sample (or `bytes`) as VS Code does. `edits`: the undo steps VS Code got; `marks`: its content-change events. */
async function openFile(format, { bytes, name, context = {}, uri } = {}) {
  if (!uri) {
    const file = path.join(tmp, `e${++n}`, name ?? `file.${format}`);
    fs.mkdirSync(path.dirname(file), { recursive: true });
    fs.writeFileSync(file, bytes ?? fs.readFileSync(path.join(SAMPLES, `sample.${format}`)));
    uri = vscode.Uri.file(file);
  }
  const provider = new host[PROVIDERS[format]](extensionUri, vscode.Uri.file(path.join(tmp, 'storage')));
  const edits = [];
  const marks = [];
  provider.onDidChangeCustomDocument((e) => (e.undo ? edits : marks).push(e));
  const doc = provider.openCustomDocument(uri, context, token);
  open.push(doc);
  const file = { format, uri, provider, doc, edits, marks, original: fs.readFileSync(uri.fsPath) };
  file.panel = await addPanel(file);
  return file;
}

async function addPanel({ provider, doc }) {
  const panel = T.createPanel();
  panel.active = true;
  panel.reveal = () => undefined;
  provider.resolveCustomEditor(doc, panel, token);
  panel.send({ type: 'ready' });
  panel.next = async (type, from = 0) => waitFor(() => panel.posted.slice(from).find((m) => m.type === type), 5000, `a '${type}' message`);
  await waitFor(() => panel.posted.some((m) => m.type === 'init' || m.type === 'error'), 10000, 'the first content');
  return panel;
}

async function startEdit(panel) {
  const from = panel.posted.length;
  panel.send({ type: 'startEdit' });
  return panel.next('editModel', from);
}

let editId = 0;
async function edit(file, text, { panel = file.panel, base = file.doc.version, op = opOf(file.format, text) } = {}) {
  const id = ++editId;
  panel.send({ type: 'edit', editId: id, baseVersion: base, intent: { kind: `${file.format}Edit`, op } });
  return waitFor(() => panel.posted.find((m) => m.type === 'editResult' && m.editId === id), 5000, `the answer to edit ${id}`);
}

async function editing(format, options) {
  const file = await openFile(format, options);
  const model = await startEdit(file.panel);
  assert.equal(model.error, undefined, JSON.stringify(model.error));
  return file;
}

const disk = (file) => fs.readFileSync(file.uri.fsPath);
/** The first text of a docx / pptx, or whether the PDF holds the note. */
async function hasText(format, bytes, text) {
  if (format === 'pdf') return bytes.toString('latin1').includes(Buffer.from(text).toString('hex'));
  const part = format === 'docx' ? 'word/document.xml' : 'ppt/slides/slide1.xml';
  return (await (await JSZip.loadAsync(bytes)).file(part).async('string')).includes(`>${text}<`);
}

// ===== only viewed =====

for (const format of FORMATS) {
  test(`${format}: without an engine the view is as before: no edit state, an edit is refused, the file is never written`, async () => {
    api.setEngine(format, undefined); // the product's own: none yet
    host.engineHooks.loaders[format] = null;
    const file = await openFile(format);
    const init = file.panel.posted.find((m) => m.type === 'init');
    assert.equal('editState' in init, false);
    assert.match((await edit(file, 'x')).reason, /not available/);
    file.panel.send({ type: 'startEdit' });
    file.panel.send({ type: 'draftTyped' });
    await file.provider.saveCustomDocument(file.doc, token);
    assert.deepEqual(disk(file), file.original);
    assert.equal(file.edits.length + file.marks.length, 0);
    assert.equal(callsOf('fs.writeFile').length, 0);
    assert.deepEqual(fs.readdirSync(path.dirname(file.uri.fsPath)), [`file.${format}`]);
  });

  test(`${format}: with an engine, a file that is only viewed never opens it; Edit without a change and Save write nothing`, async () => {
    const file = await openFile(format);
    assert.deepEqual(file.panel.posted.find((m) => m.type === 'init').editState, { editable: true, kinds: [`${format}Edit`] });
    assert.equal(demo.hooks.opened, 0);
    const { mtimeMs } = fs.statSync(file.uri.fsPath);
    const model = await startEdit(file.panel);
    assert.equal(demo.hooks.opened, 1);
    assert.deepEqual(model.ops, format === 'pdf' ? ['note'] : ['setText']);
    await file.provider.saveCustomDocument(file.doc, token);
    assert.equal(fs.statSync(file.uri.fsPath).mtimeMs, mtimeMs);
    assert.deepEqual(disk(file), file.original);
    assert.equal(file.doc.hasUnsavedChanges, false);
  });

  // ===== edit, undo, save =====

  test(`${format}: edit, undo, redo, save, .bak, save again; undo of everything saves the original bytes`, async () => {
    const file = await editing(format);
    const answer = await edit(file, 'First edit');
    assert.equal(answer.accepted, true);
    assert.ok(answer.change);
    assert.equal(file.edits.length, 1, 'one undo step');
    assert.equal(file.doc.hasUnsavedChanges, true);
    await file.edits[0].undo();
    assert.equal(file.doc.hasUnsavedChanges, false);
    assert.equal(file.panel.posted.at(-1).type === 'engineChange' || file.panel.posted.some((m) => m.type === 'engineChange' && m.origin === 'undo'), true);
    await file.edits[0].redo();
    await file.provider.saveCustomDocument(file.doc, token);
    assert.equal(await hasText(format, disk(file), 'First edit'), true);
    assert.deepEqual(fs.readFileSync(`${file.uri.fsPath}.bak`), file.original);
    assert.equal(file.doc.hasUnsavedChanges, false);
    await edit(file, 'Second edit');
    await file.provider.saveCustomDocument(file.doc, token);
    assert.equal(await hasText(format, disk(file), 'Second edit'), true);
    assert.deepEqual(fs.readFileSync(`${file.uri.fsPath}.bak`), file.original, '.bak is written once');
    await file.edits[1].undo();
    await file.edits[0].undo();
    assert.equal(file.doc.hasUnsavedChanges, true, 'undo after a save is a change');
    await file.provider.saveCustomDocument(file.doc, token);
    assert.deepEqual(disk(file), file.original);
  });

  test(`${format}: Save As writes the edited state to the new file only; of an unedited file it is an exact copy`, async () => {
    const file = await openFile(format);
    const copy = vscode.Uri.file(path.join(path.dirname(file.uri.fsPath), `copy.${format}`));
    await file.provider.saveCustomDocumentAs(file.doc, copy, token);
    assert.deepEqual(fs.readFileSync(copy.fsPath), file.original);
    await startEdit(file.panel);
    await edit(file, 'For the copy');
    await file.provider.saveCustomDocumentAs(file.doc, copy, token);
    assert.equal(await hasText(format, fs.readFileSync(copy.fsPath), 'For the copy'), true);
    assert.deepEqual(disk(file), file.original);
    assert.equal(fs.existsSync(`${file.uri.fsPath}.bak`), false);
  });

  test(`${format}: revert drops the edits, sends the editor a fresh model, and old undo steps do nothing`, async () => {
    const file = await editing(format);
    await edit(file, 'Gone');
    const from = file.panel.posted.length;
    await file.provider.revertCustomDocument(file.doc, token);
    const model = await file.panel.next('editModel', from);
    assert.equal(JSON.stringify(model.model).includes('Gone'), false);
    assert.equal(file.doc.hasUnsavedChanges, false);
    await file.edits[0].undo();
    assert.match(callsOf('info').at(-1)[1], /earlier version/);
    assert.deepEqual(disk(file), file.original);
    assert.equal((await edit(file, 'New')).accepted, true);
  });

  test(`${format}: hot exit: a backup restores the edits, the tab is dirty, and the save asks nothing when the file is the same`, async () => {
    const file = await editing(format);
    await edit(file, 'From the backup');
    const destination = vscode.Uri.file(path.join(tmp, `backup-${format}-${n}`));
    const backup = await file.provider.backupCustomDocument(file.doc, { destination }, token);
    assert.deepEqual(disk(file), file.original);
    file.doc.dispose();
    const again = await openFile(format, { uri: file.uri, context: { backupId: backup.id } });
    assert.equal(again.doc.hasUnsavedChanges, true);
    assert.equal(again.edits.length, 1, 'VS Code is told that the tab is dirty');
    await again.provider.saveCustomDocument(again.doc, token);
    assert.equal(await hasText(format, disk(file), 'From the backup'), true);
    assert.deepEqual(fs.readFileSync(`${file.uri.fsPath}.bak`), file.original);
    await startEdit(again.panel); // the restored file can be edited on
    assert.equal((await edit(again, 'And more')).accepted, true);
    await backup.delete();
    assert.equal(fs.existsSync(destination.fsPath) || fs.existsSync(`${destination.fsPath}.json`), false);
  });

  test(`${format}: a change on disk: reload while clean, a question while dirty, never a silent overwrite`, async () => {
    const file = await editing(format);
    const other = await openFile(format); // another version of the file, made by a save
    await startEdit(other.panel);
    await edit(other, 'By another program');
    await other.provider.saveCustomDocument(other.doc, token);
    const theirs = disk(other);
    let from = file.panel.posted.length;
    fs.writeFileSync(file.uri.fsPath, theirs);
    T.fireFileEvent('change', file.uri);
    await file.panel.next('editModel', from);
    await edit(file, 'Mine');
    fs.writeFileSync(file.uri.fsPath, file.original);
    fs.utimesSync(file.uri.fsPath, new Date(), new Date(Date.now() + 60000));
    api.answer('externalChange', 'Keep My Edits');
    T.fireFileEvent('change', file.uri);
    await waitFor(() => file.doc.testState.diverged, 5000, 'Keep My Edits');
    await assert.rejects(file.provider.saveCustomDocument(file.doc, token), vscode.CancellationError); // no answer = Cancel
    assert.deepEqual(disk(file), file.original);
    api.answer('diskChangedOnSave', 'Overwrite');
    await file.provider.saveCustomDocument(file.doc, token);
    assert.equal(await hasText(format, disk(file), 'Mine'), true);
    // The other answer: their version wins.
    await edit(file, 'Dropped');
    fs.writeFileSync(file.uri.fsPath, theirs);
    fs.utimesSync(file.uri.fsPath, new Date(), new Date(Date.now() + 120000));
    api.answer('externalChange', 'Reload from Disk (discard my edits)');
    T.fireFileEvent('change', file.uri);
    await waitFor(() => !file.doc.hasUnsavedChanges, 5000, 'the reload');
    assert.deepEqual(disk(file), theirs);
  });

  test(`${format}: read-only and the settings stop new edits; a dirty document can still be undone`, async () => {
    const file = await editing(format);
    await edit(file, 'Before');
    T.config.set(`fileStudio.${format}.editing`, false);
    T.fireConfigChange([`fileStudio.${format}.editing`]);
    await waitFor(() => file.panel.posted.some((m) => m.type === 'editState' && m.state.code === 'disabled'));
    assert.equal((await edit(file, 'After')).code, 'disabled');
    T.config.delete(`fileStudio.${format}.editing`);
    T.config.set('fileStudio.editing.enabled', false);
    assert.equal((await edit(file, 'After')).code, 'disabled');
    T.config.delete('fileStudio.editing.enabled');
    T.config.set('files.readonlyInclude', { '**/*': true });
    assert.equal((await edit(file, 'After')).code, 'readOnly');
    await assert.rejects(file.provider.saveCustomDocument(file.doc, token), /read-only/);
    await file.edits[0].undo();
    assert.equal(file.doc.hasUnsavedChanges, false);
    const second = await openFile(format);
    assert.equal((await startEdit(second.panel)).error.code, 'readOnly');
    assert.deepEqual(disk(file), file.original);
  });
}

// ===== answers and the stale rule =====

test('a refused edit gets one answer and a fresh model; edits the page made on top of it are stale and need no second model', async () => {
  const file = await editing('docx');
  const base = file.doc.version;
  const from = file.panel.posted.length;
  const answers = await Promise.all([edit(file, 'x', { base, op: { kind: 'setText', index: 9999, text: 'x' } }), edit(file, 'y', { base }), edit(file, 'z', { base })]);
  assert.deepEqual(answers.map((a) => a.code), ['invalid', 'stale', 'stale']);
  await file.doc.queue.run(() => undefined);
  const models = file.panel.posted.slice(from).filter((m) => m.type === 'editModel');
  assert.equal(models.length, 1);
  assert.equal((await edit(file, 'ok', { base: models[0].version })).accepted, true);
  assert.equal(file.edits.length, 1);
});

test('own edits in flight with the same base version are applied in order; one that changes nothing is no undo step', async () => {
  const file = await editing('docx');
  const base = file.doc.version;
  const answers = await Promise.all(['a', 'ab', 'abc', 'abc'].map((text) => edit(file, text, { base })));
  assert.deepEqual(answers.map((a) => a.accepted), [true, true, true, true]);
  assert.equal('change' in answers[3], false);
  assert.equal(file.edits.length, 3);
});

test('a malformed or oversized op is refused before the engine sees it, with a fresh model', async () => {
  const file = await editing('docx');
  const deep = {};
  let at = deep;
  for (let i = 0; i < 30; i++) at = at.x = {};
  for (const op of [null, [], 'x', { text: 'no kind' }, { kind: 'setText', index: NaN, text: '' }, { kind: 'setText', index: 0, text: '\ud800' }, { kind: 'setText', index: 0, text: 'x'.repeat(5e6) }, { kind: 'x', deep }, { kind: 'x', f() {} }]) {
    const answer = await edit(file, '', { op });
    assert.equal(answer.code, 'invalid');
  }
  await file.doc.queue.run(() => undefined);
  assert.ok(file.panel.posted.at(-1).type === 'editModel');
  // An intent of another format is not for this view.
  const id = ++editId;
  file.panel.send({ type: 'edit', editId: id, baseVersion: file.doc.version, intent: { kind: 'pptxEdit', op: opOf('docx', 'x') } });
  await waitFor(() => file.panel.posted.find((m) => m.editId === id && m.code === 'invalid'));
  assert.equal(file.edits.length, 0);
});

test('two panels: the other editor gets the change and its older edits are stale; a Preview panel follows after a moment', async () => {
  const file = await editing('docx');
  const editor = await addPanel(file);
  const preview = await addPanel(file);
  await startEdit(editor);
  const base = file.doc.version;
  const from = preview.posted.length;
  await edit(file, 'Seen by all');
  const change = await editor.next('engineChange');
  assert.equal(change.change.texts[0], 'Seen by all');
  assert.equal((await edit(file, 'late', { panel: editor, base })).code, 'stale');
  assert.match((await preview.next('init', from)).html, /Seen by all/);
  // Back to the Preview: the page that edited gets the new content; without a change nothing is sent.
  const before = file.panel.posted.length;
  file.panel.send({ type: 'stopEdit' });
  assert.match((await file.panel.next('init', before)).html, /Seen by all/);
  await startEdit(file.panel);
  const quiet = file.panel.posted.length;
  file.panel.send({ type: 'stopEdit' });
  await tick(100);
  assert.deepEqual(file.panel.posted.slice(quiet).filter((m) => m.type === 'init'), []);
  assert.deepEqual(disk(file), file.original);
});

test('a PDF and a presentation show their unsaved state in the Preview', async () => {
  for (const format of ['pdf', 'pptx']) {
    const file = await editing(format);
    await edit(file, 'Unsaved');
    const from = file.panel.posted.length;
    file.panel.send({ type: 'stopEdit' });
    const init = await file.panel.next('init', from);
    if (format === 'pdf') assert.equal(await hasText('pdf', Buffer.from(init.source.data), 'Unsaved'), true);
    else {
      file.panel.send({ type: 'getSlide', reqId: 1, index: 0 });
      assert.match(JSON.stringify(await file.panel.next('slide', from)), /Unsaved/);
    }
  }
});

test('engineRead is answered after the edits before it; a bad question and a panel in the Preview get an error', async () => {
  const file = await openFile('docx');
  const ask = async (reqId, query) => {
    file.panel.send({ type: 'engineRead', reqId, query });
    return waitFor(() => file.panel.posted.find((m) => m.type === 'engineReadResult' && m.reqId === reqId));
  };
  assert.ok((await ask(1, { kind: 'count' })).error);
  await startEdit(file.panel);
  assert.ok((await ask(2, { kind: 'count' })).result > 0);
  assert.equal((await ask(3, { kind: 'nonsense' })).error, 'Bad question.');
  assert.ok((await ask(4, 'broken')).error);
});

// ===== files that stay view-only =====

test('a signed file, a macro file and a damaged file stay view-only with the reason', async () => {
  const zip = await JSZip.loadAsync(fs.readFileSync(path.join(SAMPLES, 'sample.docx')));
  zip.file('_xmlsignatures/origin.sigs', '');
  const signed = await openFile('docx', { bytes: await zip.generateAsync({ type: 'nodebuffer' }) });
  assert.match((await startEdit(signed.panel)).error.reason, /signed/);
  await waitFor(() => signed.panel.posted.find((m) => m.type === 'editState' && /signed/.test(m.state.reason)));
  assert.equal((await edit(signed, 'x')).accepted, false);
  const macro = await openFile('pptx', { name: 'deck.pptm' });
  assert.match(macro.panel.posted.find((m) => m.type === 'init').editState.reason, /macros/);
  assert.equal((await startEdit(macro.panel)).error.code, 'blocked');
  const broken = await openFile('docx', { bytes: Buffer.from('not a zip') });
  assert.equal(broken.panel.posted.find((m) => m.type === 'error') !== undefined, true);
  assert.equal((await startEdit(broken.panel)).error.code, 'blocked');
});

// ===== the checks before a write =====

test('a build that touches a part without an edit, or fails its check, is never written; the edits stay', async () => {
  const file = await editing('docx');
  await edit(file, 'Kept');
  demo.hooks.touchOther = 'word/styles.xml';
  await assert.rejects(file.provider.saveCustomDocument(file.doc, token), /word\/styles\.xml changed, but no edit belongs to it/);
  delete demo.hooks.touchOther;
  demo.hooks.failVerify = true;
  await assert.rejects(file.provider.saveCustomDocument(file.doc, token), /demo verify failed.*Your edits are kept/);
  await assert.rejects(file.provider.backupCustomDocument(file.doc, { destination: vscode.Uri.file(path.join(tmp, 'nobackup')) }, token));
  assert.deepEqual(disk(file), file.original);
  assert.equal(fs.existsSync(`${file.uri.fsPath}.bak`), false);
  demo.hooks.failVerify = false;
  await file.provider.saveCustomDocument(file.doc, token);
  assert.equal(await hasText('docx', disk(file), 'Kept'), true);
});

test('a write error keeps the file, the edits and the dirty mark', async () => {
  const file = await editing('docx');
  await edit(file, 'Kept');
  host.sheetSaveHooks.fs = { ...fsp, rename: async () => { throw Object.assign(new Error('full'), { code: 'ENOSPC' }); } };
  await assert.rejects(file.provider.saveCustomDocument(file.doc, token), /full/);
  assert.deepEqual(disk(file), file.original);
  assert.equal(file.doc.hasUnsavedChanges, true);
  assert.deepEqual(fs.readdirSync(path.dirname(file.uri.fsPath)).filter((f) => f.endsWith('.tmp')), []);
});

test('the file changes between the check and the write: the save asks, Cancel writes nothing', async () => {
  const file = await editing('docx');
  await edit(file, 'Mine');
  const theirs = Buffer.concat([file.original, Buffer.alloc(0)]);
  host.sheetSaveHooks.afterVerify = () => {
    fs.writeFileSync(file.uri.fsPath, theirs);
    fs.utimesSync(file.uri.fsPath, new Date(), new Date(Date.now() + 60000));
  };
  await assert.rejects(file.provider.saveCustomDocument(file.doc, token), vscode.CancellationError);
  assert.deepEqual(disk(file), theirs);
  assert.equal(file.doc.hasUnsavedChanges, true);
});

test('an undo that fails poisons the document: no more edits, the saved file is not changed', async () => {
  const file = await editing('docx');
  await edit(file, 'One');
  demo.hooks.failUndo = true;
  await file.edits[0].undo();
  assert.equal(file.doc.testState.poisoned, true);
  assert.equal((await edit(file, 'Two')).code, 'internal');
  assert.deepEqual(disk(file), file.original);
});

test('an edit sent while a save runs waits, is applied after it, and the document is dirty', async () => {
  const file = await editing('docx');
  await edit(file, 'Saved');
  let go;
  demo.hooks.beforeBuild = () => new Promise((resolve) => (go = resolve));
  const saving = file.provider.saveCustomDocument(file.doc, token);
  await waitFor(() => go);
  const answer = edit(file, 'After the save');
  delete demo.hooks.beforeBuild;
  go();
  await saving;
  assert.equal((await answer).accepted, true);
  assert.equal(file.doc.hasUnsavedChanges, true);
  assert.equal(await hasText('docx', disk(file), 'Saved'), true);
});

// ===== hot exit and drafts =====

test('a hot-exit backup is built outside the queue (typing goes on); a damaged backup is kept as a copy and the file is opened', async () => {
  const file = await editing('docx');
  await edit(file, 'State one');
  let go;
  demo.hooks.beforeBuild = () => new Promise((resolve) => (go = resolve));
  const destination = vscode.Uri.file(path.join(tmp, 'backup-parallel'));
  const pending = file.provider.backupCustomDocument(file.doc, { destination }, token);
  await waitFor(() => go);
  delete demo.hooks.beforeBuild;
  assert.equal((await edit(file, 'State two')).accepted, true);
  go();
  await pending;
  assert.equal(await hasText('docx', fs.readFileSync(destination.fsPath), 'State one'), true, 'the backup holds the state it was asked for');
  fs.appendFileSync(destination.fsPath, 'damage');
  const again = await openFile('docx', { uri: file.uri, context: { backupId: destination.toString() } });
  assert.equal(again.doc.hasUnsavedChanges, false);
  assert.match(callsOf('warning').at(-1)[1], /could not restore the unsaved changes/);
  assert.equal(fs.readdirSync(path.join(tmp, 'storage', 'restore-failed')).length, 1);
});

test('typed text that is not sent yet marks the tab; Save asks the editor for it first', async () => {
  const file = await editing('docx');
  file.panel.send({ type: 'draftTyped' });
  await waitFor(() => file.marks.length === 1);
  const from = file.panel.posted.length;
  const saving = file.provider.saveCustomDocument(file.doc, token);
  const { id } = await file.panel.next('flushRequest', from);
  await edit(file, 'Typed last');
  file.panel.send({ type: 'flushed', id });
  await saving;
  assert.equal(await hasText('docx', disk(file), 'Typed last'), true);
  assert.equal(file.doc.hasUnsavedChanges, false);
});

test('a letter typed after the editor sent its text, before the file is written, keeps the tab marked', async () => {
  const file = await editing('docx');
  file.panel.send({ type: 'draftTyped' });
  await waitFor(() => file.marks.length === 1);
  const from = file.panel.posted.length;
  const saving = file.provider.saveCustomDocument(file.doc, token);
  const { id } = await file.panel.next('flushRequest', from);
  await edit(file, 'First part');
  file.panel.send({ type: 'draftTyped' });
  file.panel.send({ type: 'flushed', id });
  await saving;
  assert.equal(await hasText('docx', disk(file), 'First part'), true);
  assert.equal(file.doc.draftPending, true);
  await waitFor(() => file.marks.length >= 3); // the text, and the mark after the save
});

test('a letter typed while a save writes and the next one waits (Auto Save) keeps the tab marked', async () => {
  const file = await editing('docx');
  await edit(file, 'First part');
  let write;
  host.sheetSaveHooks.fs = { ...fsp, copyFile: async (...a) => { await new Promise((resolve) => (write = resolve)); return fsp.copyFile(...a); } };
  const first = file.provider.saveCustomDocument(file.doc, { ...token });
  await waitFor(() => write);
  const second = file.provider.saveCustomDocument(file.doc, token);
  file.panel.send({ type: 'draftTyped' });
  await tick();
  write();
  await Promise.all([first, second]);
  assert.equal(await hasText('docx', disk(file), 'First part'), true);
  assert.equal(file.doc.draftPending, true, 'no save has asked the editor for the letter');
  const { length } = file.marks;
  await waitFor(() => file.marks.length > length);
});

test('no dirty mark is sent while a revert runs (VS Code shows the tab clean as soon as it asks for one)', async () => {
  const file = await editing('docx');
  await edit(file, 'Saved');
  await file.provider.saveCustomDocument(file.doc, token); // marks the tab again 150, 600 and 2000 ms later when it is dirty
  await edit(file, 'Dropped');
  const slow = file.doc.queue.run(() => tick(400));
  const { length } = file.marks;
  await file.provider.revertCustomDocument(file.doc, token);
  await slow;
  assert.equal(file.marks.length, length);
  assert.equal(file.doc.hasUnsavedChanges, false);
});

test('the engine is closed on revert and when the document is closed', async () => {
  const file = await editing('docx');
  await file.provider.revertCustomDocument(file.doc, token);
  await waitFor(() => demo.hooks.opened === 2);
  file.doc.dispose();
  await waitFor(() => demo.hooks.closed === 2);
});
