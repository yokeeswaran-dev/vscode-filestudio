// VS Code keeps a program file that was cut short (its tab closed while it loaded) and gives it to every new page of the
// same editor type. FileStudio has to notice that at start-up, clear the cache and load the page again.
'use strict';
const assert = require('node:assert/strict');
const vscode = require('vscode');
const h = require('./helpers');
const { connection } = require('./webview-driver');

const FILES = { md: '# Title\n\ntext\n', csv: 'a,b\n1,2\n' };

async function openReady(t, name, text) {
  const uri = h.writeBytes(name, Buffer.from(text));
  await h.openWith(uri);
  await h.waitFor(() => {
    try {
      return t.state(uri.toString()).viewReady;
    } catch {
      return false;
    }
  }, { timeout: 30_000, message: `${name} to be ready` });
  return uri;
}

/** Runs `fn` in the page of a FileStudio view of this kind. */
async function inPage(kind, fn, args) {
  const cdp = await connection();
  for (const ctx of [...cdp.contexts.values()].reverse()) {
    const found = await cdp.evaluate(ctx, () => document.body?.dataset.kind ?? '').catch(() => '');
    if (found === kind) return cdp.evaluate(ctx, fn, args);
  }
  throw new Error(`no ${kind} page`);
}

/** Leaves only this share of a program file in the cache; false when it is not there yet. */
const cutFile = (kind, file, share) =>
  inPage(kind, async (path, part) => {
    const cache = await caches.open((await caches.keys()).find((name) => name.startsWith('vscode-resource-cache')));
    const request = (await cache.keys()).find((r) => new URL(r.url).pathname.includes(path));
    if (!request) return false;
    const answer = await cache.match(request);
    const text = await answer.clone().text();
    await cache.put(request, new Response(text.slice(0, text.length * part), { headers: answer.headers }));
    return true;
  }, [`/${file}`, share]).catch(() => false);

/** The page was really loaded again: the cut file came out of the cache. */
const loadedAgain = (mark) =>
  h.waitFor(() => h.logSince(mark).some((e) => e.text.includes('loading the page again')), { message: 'the log line about the new page' });

suite('A program file cut short in the cache of VS Code', () => {
  let t;
  suiteSetup(async () => {
    const ext = h.extension();
    t = (await ext.activate()) ?? ext.exports;
  });
  teardown(() => h.closeAll());

  for (const [ext, kind] of [['md', 'markdown'], ['csv', 'csv']]) {
    for (const file of ['dist/viewer.js', 'media/viewer.css', 'dist/viewer.css']) {
      for (const part of [0, 0.5]) {
        test(`${ext}: ${file} ${part ? 'cut in the middle' : 'empty'}: the next file still opens`, async () => {
          await openReady(t, `zz-cut-a.${ext}`, FILES[ext]);
          const cut = () => cutFile(kind, file, part);
          await h.waitFor(cut, { timeout: 15_000, message: `${file} in the cache` });
          await h.closeAll();
          const mark = h.logMark();
          await openReady(t, `zz-cut-b.${ext}`, FILES[ext]);
          await loadedAgain(mark);
          const styled = () => inPage(kind, () => {
            const style = getComputedStyle(document.documentElement);
            return !document.querySelector('.fv-boot') && !!style.getPropertyValue('--fv-main-css') && !!style.getPropertyValue('--fv-lib-css');
          }).catch(() => false);
          await h.waitFor(styled, { timeout: 15_000, message: 'the page with all its styles' });
        });
      }
    }
  }

  for (const file of ['dist/chunks/pdf-', 'dist/pdf.worker.min.mjs']) {
    test(`pdf: ${file} cut in the middle: the next file still opens`, async () => {
      const open = async (name) => {
        h.copyFile('sample.pdf', name);
        await h.openWith(h.fileUri(name));
        await h.waitFor(() => inPage('pdf', () => !!document.querySelector('.pdfViewer .page canvas')).catch(() => false), { timeout: 30_000, message: `the pages of ${name}` });
      };
      await open('zz-cut-a.pdf');
      await h.waitFor(() => cutFile('pdf', file, 0.5), { timeout: 15_000, message: `${file} in the cache` });
      await h.closeAll();
      const mark = h.logMark();
      await open('zz-cut-b.pdf');
      await loadedAgain(mark);
    });
  }
});
