// 0.2.1 save side of big workbooks: one shared unpack of a big part, the patch check that skips sheets the row index already
// checked (and the per-row check at edit time), and a sliced V3 with many expected cells. Run with `npm test`.
const { test } = require('node:test');
const assert = require('node:assert/strict');
const ExcelJS = require('exceljs');
const JSZip = require('jszip');

const S = require('../.out/sheet.js');

const ROWS = 400;
const LAZY = { sheetBytes: 1000, chunkRows: 40, keepRows: 150, maxRequestRows: 2000, sstBytes: 2 * 1024 * 1024, scanBytes: 4 << 20 };
const DEFAULT_TUNING = { ...S.lazyTuning };
test.afterEach(() => Object.assign(S.lazyTuning, DEFAULT_TUNING));

async function bookBytes() {
  const wb = new ExcelJS.Workbook();
  const ws = wb.addWorksheet('Big');
  for (let r = 1; r <= ROWS; r++) {
    ws.getCell(r, 1).value = r;
    ws.getCell(r, 2).value = `row ${r}`;
    ws.getCell(r, 3).value = r * 2;
  }
  return new Uint8Array(await wb.xlsx.writeBuffer());
}

/** The sheet with the cells of row 5 (0-based 4) written in the wrong order: a row the scan of 0.2.0 refuses. */
async function disorderedBytes() {
  const zip = await JSZip.loadAsync(await bookBytes());
  const name = Object.keys(zip.files).find((n) => /worksheets\/sheet1\.xml$/.test(n));
  const xml = await zip.file(name).async('string');
  const out = xml.replace(/(<row r="5"[^>]*>)([\s\S]*?)(<\/row>)/, (_m, open, body, close) => {
    const cells = body.match(/<c [\s\S]*?<\/c>/g);
    assert.ok(cells && cells.length === 3, 'three cells in row 5');
    return open + cells.reverse().join('') + close;
  });
  assert.notEqual(out, xml);
  zip.file(name, out);
  return new Uint8Array(await zip.generateAsync({ type: 'uint8array', compression: 'DEFLATE' }));
}

test('save big: a big deflated part is unpacked once per package; another copy of the bytes is unpacked on its own', async () => {
  const zip = new JSZip();
  zip.file('a.txt', 'x'.repeat(6 << 20));
  zip.file('small.txt', 'tiny');
  const data = new Uint8Array(await zip.generateAsync({ type: 'uint8array', compression: 'DEFLATE' }));
  const z1 = S.parseZip(data);
  const z2 = S.parseZip(data); // a new package object over the same bytes
  const a = await S.readEntry(z1, z1.get('a.txt'));
  const b = await S.readEntry(z2, z2.get('a.txt'));
  assert.equal(a.length, 6 << 20);
  assert.equal(a, b, 'the same Buffer object');
  // both asked at once: one unpack
  const z3 = S.parseZip(new Uint8Array(data)); // copy: new memory
  const [c, d] = await Promise.all([S.readEntry(z3, z3.get('a.txt')), S.readEntry(z3, z3.get('a.txt'))]);
  assert.equal(c, d, 'concurrent callers share one unpack');
  assert.notEqual(c, a, 'other bytes, other unpack');
  assert.ok(c.equals(a));
  // a small part is not cached
  const s1 = await S.readEntry(z1, z1.get('small.txt'));
  const s2 = await S.readEntry(z1, z1.get('small.txt'));
  assert.notEqual(s1, s2);
  assert.equal(s1.toString(), 'tiny');
});

test('save big: a damaged big part is refused every time (a failed unpack is not cached)', async () => {
  const zip = new JSZip();
  zip.file('a.txt', 'y'.repeat(5 << 20));
  const data = Buffer.from(await zip.generateAsync({ type: 'uint8array', compression: 'DEFLATE' }));
  const z = S.parseZip(data);
  const e = z.get('a.txt');
  data[e.dataStart + 100] ^= 0xff; // flip a bit inside the deflate stream
  await assert.rejects(() => S.readEntry(z, e), S.ZipError);
  await assert.rejects(() => S.readEntry(z, e), S.ZipError);
});

test('save big: the patch check skips a sheet the row index checked; without the skip it still refuses disordered cells', async () => {
  const bytes = await disorderedBytes();
  const full = await S.checkPatchable(bytes);
  assert.equal(full.ok, false, 'the full scan refuses cells out of order');
  Object.assign(S.lazyTuning, LAZY);
  const wb = await S.loadWorkbookLazy(bytes);
  const parts = S.lazyPartsOf(wb);
  assert.equal(parts.size, 1);
  assert.deepEqual(await S.checkPatchable(bytes, { skipSheetParts: parts }), { ok: true });
  // a part that is not in the set is still scanned
  assert.equal((await S.checkPatchable(bytes, { skipSheetParts: new Set(['xl/worksheets/other.xml']) })).ok, false);
});

test('save big: editing a row whose cells are out of order is refused with a text; other rows load and edit', async () => {
  Object.assign(S.lazyTuning, LAZY);
  const bytes = await disorderedBytes();
  const model = S.workbookToModel(await S.loadWorkbookLazy(bytes));
  const id = model.getMeta().sheets[0].id;
  await assert.rejects(() => model.ensureRows(id, [{ r0: 4, r1: 4 }], true, true), S.LazyLimitError);
  await assert.rejects(() => model.ensureRows(id, [{ r0: 3, r1: 6 }], true, true), /not in a form FileStudio can edit safely/);
  // only this edit is refused: the text must not say that the file is read-only
  await assert.rejects(() => model.ensureRows(id, [{ r0: 4, r1: 4 }], true, true), (err) => !/read-only/i.test(err.message) && /not changed/.test(err.message));
  await model.ensureRows(id, [{ r0: 10, r1: 12 }], true, true); // fine
  await model.ensureRows(id, [{ r0: 4, r1: 4 }]); // only looking at the row is allowed
});

test('save big: V3 with thousands of expected cells (shared strings split in slices) passes, and a wrong value still fails', async () => {
  const base = await bookBytes();
  const cells = [];
  const expect = [];
  for (let i = 0; i < 3000; i++) {
    const r = i % ROWS;
    const c = 3 + Math.floor(i / ROWS);
    const value = i % 2 ? { t: 'n', v: i + 0.5 } : { t: 's', v: `text ${i} <&>` };
    cells.push([r, c, { value }]);
    expect.push({ sheet: 1, r, c, value });
  }
  const ops = [{ kind: 'cells', sheet: 1, cells }];
  const built = await S.buildXlsx(base, ops);
  await S.verifyXlsx(base, built.bytes, ops, expect, { deep: false });
  const wrong = expect.map((e, i) => (i === 2999 ? { ...e, value: { t: 's', v: 'not this' } } : e));
  await assert.rejects(() => S.verifyXlsx(base, built.bytes, ops, wrong, { deep: false }), (err) => err instanceof S.SaveVerifyError && err.step === 'V3');
});

test('save big: a part deflated in independent pieces is one valid deflate stream (size, CRC, content, other tools)', async () => {
  const zlib = require('node:zlib');
  Object.assign(S.zipDeflateTuning, { chunkedBytes: 2 << 20, pieceBytes: 1 << 20, parallel: 3 });
  try {
    const base = new JSZip();
    base.file('a.txt', 'old');
    base.file('b.txt', 'keep');
    const zip = S.parseZip(new Uint8Array(await base.generateAsync({ type: 'uint8array', compression: 'DEFLATE' })));
    // three buffers of unequal sizes, 5.3 MB in all: pieces cut inside buffers; text that compresses
    const mk = (n, seed) => Buffer.from(Array.from({ length: Math.ceil(n / 40) }, (_, i) => `<c r="A${i + seed}"><v>${(i * 7919) % 10007}</v></c>`).join('').slice(0, n));
    const parts = [mk(1_500_001, 1), mk(2_700_003, 9), mk(1_100_000, 99)];
    const whole = Buffer.concat(parts);
    for (const tuning of [{ chunkedBytes: 2 << 20 }, { chunkedBytes: 1 << 30 }]) {
      Object.assign(S.zipDeflateTuning, tuning);
      const written = await S.writeZip(zip, new Map([['a.txt', parts]]));
      const out = S.parseZip(written.bytes);
      const entry = out.get('a.txt');
      assert.equal(entry.usize, whole.length);
      assert.ok(whole.equals(await S.readEntry(out, entry)), 'readEntry: size and CRC match');
      const raw = written.bytes.subarray(entry.dataStart, entry.dataStart + entry.csize);
      assert.ok(whole.equals(zlib.inflateRawSync(raw)), 'zlib');
      const viaJsZip = await (await JSZip.loadAsync(written.bytes)).file('a.txt').async('nodebuffer');
      assert.ok(whole.equals(viaJsZip), 'jszip');
      assert.equal(await (await JSZip.loadAsync(written.bytes)).file('b.txt').async('string'), 'keep');
    }
  } finally {
    Object.assign(S.zipDeflateTuning, { chunkedBytes: 16 << 20, pieceBytes: 8 << 20, parallel: 4 });
  }
});

test('save big: a cancelled save stops the pieces of a big part (the cancel error comes out)', async () => {
  Object.assign(S.zipDeflateTuning, { chunkedBytes: 1 << 20, pieceBytes: 256 << 10, parallel: 2 });
  try {
    const base = new JSZip();
    base.file('a.txt', 'old');
    const zip = S.parseZip(new Uint8Array(await base.generateAsync({ type: 'uint8array', compression: 'DEFLATE' })));
    let calls = 0;
    await assert.rejects(
      () => S.writeZip(zip, new Map([['a.txt', [Buffer.alloc(3 << 20, 97)]]]), { onYield: () => { if (++calls > 2) throw new Error('cancelled'); } }),
      /cancelled/,
    );
  } finally {
    Object.assign(S.zipDeflateTuning, { chunkedBytes: 16 << 20, pieceBytes: 8 << 20, parallel: 4 });
  }
});

// ----- V4 in a worker thread -----

/** `sheets` worksheets of about 2.7 MB XML each (each small enough for V4, together a long ExcelJS reload). */
async function manySheetsBytes(sheets) {
  const wb = new ExcelJS.Workbook();
  for (let i = 1; i <= sheets; i++) wb.addWorksheet('S' + i).getCell(1, 1).value = 1;
  const zip = await JSZip.loadAsync(await wb.xlsx.writeBuffer());
  for (let i = 1; i <= sheets; i++) {
    const rows = ['<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><sheetData>'];
    for (let r = 1; r <= 55000; r++) rows.push(`<row r="${r}"><c r="A${r}"><v>${r * 7}</v></c></row>`);
    rows.push('</sheetData></worksheet>');
    zip.file(`xl/worksheets/sheet${i}.xml`, rows.join(''));
  }
  return new Uint8Array(await zip.generateAsync({ type: 'uint8array', compression: 'DEFLATE' }));
}

/** Runs `fn` and returns the longest time the event loop could not run a 5 ms timer (ms). */
async function longestBlock(fn) {
  let max = 0;
  let last = performance.now();
  const timer = setInterval(() => {
    const now = performance.now();
    max = Math.max(max, now - last - 5);
    last = now;
  }, 5);
  try {
    await fn();
  } finally {
    clearInterval(timer);
  }
  return Math.max(max, performance.now() - last - 5);
}

const WORKER_SCRIPT = require('path').join(__dirname, '..', '.out', 'sheet.js');

test('save big: build + verify of a workbook with six 2.7 MB sheets (V4 on) run in a worker thread: no block over 250 ms (checked with FS_PERF=1)', async () => {
  S.saveWorker.script = WORKER_SCRIPT;
  try {
    const base = await manySheetsBytes(6);
    assert.ok(S.deepVerifyAllowed(base), 'V4 runs for this file');
    const ops = [];
    const expect = [];
    for (let s = 1; s <= 6; s++) {
      ops.push({ kind: 'cells', sheet: s, cells: [[10, 0, { value: { t: 'n', v: 4242 } }]] });
      expect.push({ sheet: s, r: 10, c: 0, value: { t: 'n', v: 4242 } });
    }
    let built;
    const block = await longestBlock(async () => {
      built = await S.buildXlsx(base, ops);
      await S.verifyXlsx(base, built.bytes, ops, expect, { deep: true });
    });
    // A timing budget is only checked on request (FS_PERF=1): npm test runs files in parallel and CPU load makes timers late.
    if (process.env.FS_PERF) assert.ok(block < 250, `longest block ${Math.round(block)} ms`);
    S.saveWorker.script = undefined;
    assert.ok(Buffer.from(built.bytes).equals(Buffer.from((await S.buildXlsx(base, ops)).bytes)), 'the worker builds the same bytes');
    S.saveWorker.script = WORKER_SCRIPT;
    assert.equal((await S.buildXlsx(base, [])).bytes, base, 'nothing to change: the original bytes themselves');
    // a failed check comes back from the worker with its step
    const wrong = expect.map((e, i) => (i === 5 ? { ...e, value: { t: 'n', v: 1 } } : e));
    await assert.rejects(() => S.verifyXlsx(base, built.bytes, ops, wrong, { deep: true }), (err) => err instanceof S.SaveVerifyError && err.step === 'V3');
    // cancel: the worker stops and the cancel error comes out
    await assert.rejects(() => S.verifyXlsx(base, built.bytes, ops, expect, { deep: true, onYield: () => { throw new Error('cancelled'); } }), /cancelled/);
  } finally {
    S.saveWorker.script = undefined;
  }
});

// ===== round 3 (fix round): save worker limits, zlib chunk, error class, V2 for small sheets =====

const path = require('path');
const os = require('os');
const fs = require('fs');
const DEFAULT_WORKER_TUNING = S.saveWorkerTuning ? { ...S.saveWorkerTuning } : undefined;
function resetWorker() {
  S.saveWorker.script = undefined;
  delete S.saveWorker.onFallback;
  if (DEFAULT_WORKER_TUNING) Object.assign(S.saveWorkerTuning, DEFAULT_WORKER_TUNING);
}
const cellOps = (v) => [{ kind: 'cells', sheet: 1, cells: [[2, 0, { value: { t: 'n', v } }]] }];
const cellExpect = (v) => [{ sheet: 1, r: 2, c: 0, value: { t: 'n', v } }];

test('save big r3: a big part is unpacked with 4 MB zlib chunks (64 KB chunks were 10-15x slower in Electron)', async () => {
  const zlib = require('zlib');
  const real = zlib.createInflateRaw;
  const sizes = [];
  const spy = (o) => {
    sizes.push(o?.chunkSize);
    return real(o);
  };
  Object.defineProperty(zlib, 'createInflateRaw', { value: spy, configurable: true }); // not writable: plain assignment is ignored
  try {
    const zip = new JSZip();
    zip.file('a.txt', 'y'.repeat(6 << 20));
    const z = S.parseZip(new Uint8Array(await zip.generateAsync({ type: 'uint8array', compression: 'DEFLATE' })));
    assert.equal((await S.readEntry(z, z.get('a.txt'))).length, 6 << 20);
  } finally {
    Object.defineProperty(zlib, 'createInflateRaw', { value: real, configurable: true });
  }
  assert.ok(sizes.length > 0 && sizes.every((n) => n >= 4 << 20), `chunk sizes ${sizes}`);
});

test('save big r3: a small workbook is built and checked on the calling thread (no worker start for a 54 KB-like file)', async () => {
  const base = await bookBytes();
  S.saveWorker.script = WORKER_SCRIPT;
  try {
    const started = S.saveWorkerStats.started;
    const built = await S.buildXlsx(base, cellOps(5));
    await S.verifyXlsx(base, built.bytes, cellOps(5), cellExpect(5), { deep: true });
    assert.equal(S.saveWorkerStats.started, started, 'no worker for a small file');
  } finally {
    resetWorker();
  }
});

test('save big r3: no edits (ops = []) never needs the worker: the original bytes come back', async () => {
  const base = await bookBytes();
  S.saveWorker.script = path.join(__dirname, 'no-such-worker.js');
  S.saveWorkerTuning.minBytes = 0;
  try {
    const started = S.saveWorkerStats.started;
    assert.equal((await S.buildXlsx(base, [])).bytes, base);
    assert.equal(S.saveWorkerStats.started, started, 'no worker start (not even one that falls back)');
  } finally {
    resetWorker();
  }
});

test('save big r3: saves at the same time run one worker at a time; a cancelled waiting job starts no worker', async () => {
  const base = await bookBytes();
  S.saveWorker.script = WORKER_SCRIPT;
  S.saveWorkerTuning.minBytes = 0;
  S.saveWorkerStats.peak = 0;
  try {
    const one = async (v) => {
      const built = await S.buildXlsx(base, cellOps(v));
      await S.verifyXlsx(base, built.bytes, cellOps(v), cellExpect(v), { deep: true });
    };
    const started = S.saveWorkerStats.started;
    const first = one(11); // takes the slot at once; the cancelled job below waits behind it
    const cancelled = S.buildXlsx(base, cellOps(1), { onYield: () => { throw new Error('cancelled'); } });
    await Promise.all([first, one(12), one(13), assert.rejects(cancelled, /cancelled/)]);
    assert.equal(S.saveWorkerStats.peak, 1, 'never two workers at once');
    assert.equal(S.saveWorkerStats.started - started, 6, 'three builds + three checks; the cancelled job started none');
    assert.equal(S.saveWorkerStats.running, 0);
  } finally {
    resetWorker();
  }
});

test('save big r3: a worker that cannot start falls back to the calling thread once (logged); a worker that dies during the job fails closed', async () => {
  const base = await bookBytes();
  const built = await S.buildXlsx(base, cellOps(77));
  const why = [];
  S.saveWorker.script = path.join(__dirname, 'no-such-worker.js');
  S.saveWorker.onFallback = (text) => why.push(text);
  S.saveWorkerTuning.minBytes = 0;
  try {
    await S.verifyXlsx(base, built.bytes, cellOps(77), cellExpect(77), { deep: true });
    await assert.rejects(() => S.verifyXlsx(base, built.bytes, cellOps(77), cellExpect(78), { deep: true }), (err) => err instanceof S.SaveVerifyError);
    assert.ok(why.length >= 1 && /no-such-worker|Cannot find/i.test(why[0]), String(why));
    // started, then gone without an answer: no fallback, the check fails (nothing may be written)
    const dir = fs.mkdtempSync(path.join(os.tmpdir(), 'fs-worker-'));
    const dying = path.join(dir, 'dying.js');
    fs.writeFileSync(dying, "require('worker_threads').parentPort.postMessage({ ready: true }); setTimeout(() => process.exit(3), 20);");
    S.saveWorker.script = dying;
    try {
      await assert.rejects(() => S.verifyXlsx(base, built.bytes, cellOps(77), cellExpect(77), { deep: true }), (err) => err instanceof S.SaveVerifyError && /exit code 3/.test(err.message));
      await assert.rejects(() => S.buildXlsx(base, cellOps(77)), /could not be built \(exit code 3\)/);
      // p13: one buildVerify job is a build failure until the worker says it checks, a V1 failure after that
      await assert.rejects(() => S.buildAndVerifyXlsx(base, cellOps(77), cellExpect(77), { deep: true }), (err) => !(err instanceof S.SaveVerifyError) && /could not be built \(exit code 3\)/.test(err.message));
      fs.writeFileSync(dying, "const p = require('worker_threads').parentPort; p.postMessage({ ready: true }); p.postMessage({ phase: 'verify' }); setTimeout(() => process.exit(3), 20);");
      await assert.rejects(() => S.buildAndVerifyXlsx(base, cellOps(77), cellExpect(77), { deep: true }), (err) => err instanceof S.SaveVerifyError && /exit code 3/.test(err.message));
    } finally {
      fs.rmSync(dir, { recursive: true, force: true });
    }
  } finally {
    resetWorker();
  }
});

test('save big r3: an error from the worker keeps its class (PatchError) and the worker stack', async () => {
  const base = await bookBytes();
  const bad = [{ kind: 'cells', sheet: 1, cells: [[2, 1, { value: { t: 's', v: 'a\uD800b' } }]] }];
  await assert.rejects(() => S.buildXlsx(base, bad), (err) => err instanceof S.PatchError);
  S.saveWorker.script = WORKER_SCRIPT;
  S.saveWorkerTuning.minBytes = 0;
  try {
    await assert.rejects(() => S.buildXlsx(base, bad), (err) => err instanceof S.PatchError && /save worker/.test(err.stack));
  } finally {
    resetWorker();
  }
});

test('save big r3: V2 compares the untouched rows of a small rewritten sheet byte for byte (one changed digit fails)', async () => {
  const base = new Uint8Array(await (await JSZip.loadAsync(await bookBytes())).generateAsync({ type: 'uint8array', compression: 'DEFLATE' }));
  const ops = cellOps(9);
  const built = await S.buildXlsx(base, ops);
  const z = await JSZip.loadAsync(built.bytes);
  const name = Object.keys(z.files).find((n) => /worksheets\/sheet1\.xml$/.test(n));
  const xml = await z.file(name).async('string');
  const changed = xml.replace(/(<row r="50"[\s\S]*?<v>)(\d)/, (_m, head, d) => head + String((Number(d) + 1) % 10));
  assert.notEqual(changed, xml);
  z.file(name, changed);
  const bytes = new Uint8Array(await z.generateAsync({ type: 'uint8array', compression: 'DEFLATE' }));
  await S.verifyXlsx(base, built.bytes, ops, cellExpect(9), { deep: false });
  await assert.rejects(() => S.verifyXlsx(base, bytes, ops, cellExpect(9), { deep: false }), (err) => err instanceof S.SaveVerifyError && err.step === 'V2');
});

// ===== 0.2.1 p13: one unpack per save (build + verify together), damaged rows that are not edited =====

/** bookBytes() with a sheet1 of 80,000 number rows (about 5 MB of XML: a part the inflate cache shares). */
async function bigSheetBytes() {
  const zip = await JSZip.loadAsync(await bookBytes());
  const name = Object.keys(zip.files).find((n) => /worksheets\/sheet1\.xml$/.test(n));
  const xml = await zip.file(name).async('string');
  const rows = [];
  for (let r = 1; r <= 80000; r++) rows.push(`<row r="${r}"><c r="A${r}"><v>${r}</v></c><c r="B${r}"><v>${r * 3}</v></c></row>`);
  const out = xml.replace(/<sheetData>[\s\S]*<\/sheetData>/, `<sheetData>${rows.join('')}</sheetData>`).replace(/<dimension ref="[^"]*"/, '<dimension ref="A1:B80000"');
  zip.file(name, out);
  return new Uint8Array(await zip.generateAsync({ type: 'uint8array', compression: 'DEFLATE' }));
}

test('save big p13: buildAndVerifyXlsx unpacks the big sheet of the original once for build and verify (even after a GC between them)', async () => {
  require('v8').setFlagsFromString('--expose-gc');
  const gc = require('vm').runInNewContext('gc');
  const base = await bigSheetBytes();
  const ops = cellOps(4242);
  const zlib = require('zlib');
  const real = zlib.createInflateRaw;
  let big = 0;
  const spy = (o) => {
    if ((o?.chunkSize ?? 0) > 4 << 20) big++;
    return real(o);
  };
  Object.defineProperty(zlib, 'createInflateRaw', { value: spy, configurable: true });
  let phases = 0;
  try {
    const built = await S.buildAndVerifyXlsx(base, ops, cellExpect(4242), { deep: false, onVerify: () => { phases++; gc(); } });
    assert.notEqual(built.bytes, base);
    assert.ok(built.report.changedParts.some((p) => /sheet1\.xml$/.test(p)));
  } finally {
    Object.defineProperty(zlib, 'createInflateRaw', { value: real, configurable: true });
  }
  assert.equal(phases, 1, 'onVerify is called once, between build and verify');
  assert.equal(big, 2, 'the original sheet once (shared by build and verify) + the new sheet once (V1 checks it)');
});

test('save big p13: buildAndVerifyXlsx runs build + verify in ONE worker; same bytes as the calling thread; a failed check and a cancel still fail', async () => {
  const base = await bookBytes();
  S.saveWorker.script = WORKER_SCRIPT;
  S.saveWorkerTuning.minBytes = 0;
  try {
    const started = S.saveWorkerStats.started;
    let phases = 0;
    const built = await S.buildAndVerifyXlsx(base, cellOps(31), cellExpect(31), { deep: true, onVerify: () => phases++ });
    assert.equal(S.saveWorkerStats.started - started, 1, 'one worker for build + verify');
    assert.equal(phases, 1, 'the worker says when the check starts');
    S.saveWorker.script = undefined;
    const here = await S.buildAndVerifyXlsx(base, cellOps(31), cellExpect(31), { deep: true });
    assert.ok(Buffer.from(built.bytes).equals(Buffer.from(here.bytes)), 'the worker builds the same bytes');
    S.saveWorker.script = WORKER_SCRIPT;
    await assert.rejects(() => S.buildAndVerifyXlsx(base, cellOps(31), cellExpect(32), { deep: true }), (err) => err instanceof S.SaveVerifyError && err.step === 'V3');
    await assert.rejects(() => S.buildAndVerifyXlsx(base, cellOps(31), cellExpect(31), { deep: true, onYield: () => { throw new Error('cancelled'); } }), /cancelled/);
    const same = await S.buildAndVerifyXlsx(base, [], [], { deep: true });
    assert.equal(same.bytes, base, 'nothing to change: the original bytes themselves');
  } finally {
    resetWorker();
  }
});

test('save big p13: a damaged row between the edited rows does not refuse the edit; an edited damaged row is refused and named', async () => {
  Object.assign(S.lazyTuning, LAZY);
  const bytes = await disorderedBytes(); // row 5 (0-based 4) is damaged
  const model = S.workbookToModel(await S.loadWorkbookLazy(bytes));
  const id = model.getMeta().sheets[0].id;
  const box = (r) => ({ r0: r, r1: r, c0: 0, c1: 0 });
  await model.ensureRows(id, [{ r0: 3, r1: 6 }], true, true, [box(3), box(6)]); // rows 4 and 7 edited: accepted
  await assert.rejects(() => model.ensureRows(id, [{ r0: 3, r1: 6 }], true, true, [box(3), box(4)]), /^Error: Row 5 is not in a form FileStudio can edit safely|Row 5 is not in a form FileStudio can edit safely/);
  // the save of the accepted edit leaves the damaged row as it is
  const ops = [{ kind: 'cells', sheet: 1, cells: [[3, 0, { value: { t: 'n', v: 40 } }], [6, 0, { value: { t: 'n', v: 70 } }]] }];
  const expect = [{ sheet: 1, r: 3, c: 0, value: { t: 'n', v: 40 } }, { sheet: 1, r: 6, c: 0, value: { t: 'n', v: 70 } }];
  const built = await S.buildAndVerifyXlsx(bytes, ops, expect, { deep: false });
  const z = await JSZip.loadAsync(built.bytes);
  const xml = await z.file(Object.keys(z.files).find((n) => /worksheets\/sheet1\.xml$/.test(n))).async('string');
  const zb = await JSZip.loadAsync(bytes);
  const xmlBase = await zb.file(Object.keys(zb.files).find((n) => /worksheets\/sheet1\.xml$/.test(n))).async('string');
  const row5 = (x) => /<row r="5"[\s\S]*?<\/row>/.exec(x)[0];
  assert.equal(row5(xml), row5(xmlBase), 'the damaged row is byte for byte the same');
});

test('save big p13: one save walks the rows of the big sheet twice (original once, new once): the check reuses the walks', async () => {
  const base = await bigSheetBytes();
  const ops = [{ kind: 'cells', sheet: 1, cells: [[2, 0, { value: { t: 'n', v: 7 } }], [79998, 1, { value: { t: 'n', v: 8 } }]] }];
  const expect = [{ sheet: 1, r: 2, c: 0, value: { t: 'n', v: 7 } }, { sheet: 1, r: 79998, c: 1, value: { t: 'n', v: 8 } }];
  const rowEnd = Buffer.from('</row>');
  const real = Buffer.prototype.indexOf;
  let walks = 0;
  Buffer.prototype.indexOf = function (needle, ...rest) {
    if (Buffer.isBuffer(needle) && needle.equals(rowEnd)) walks++;
    return real.call(this, needle, ...rest);
  };
  try {
    await S.buildAndVerifyXlsx(base, ops, expect, { deep: false });
    // a wrong cell is still found (V3) when the rows come from the earlier walk
    await assert.rejects(() => S.buildAndVerifyXlsx(base, ops, [{ ...expect[1], value: { t: 'n', v: 9 } }], { deep: false }), (err) => err instanceof S.SaveVerifyError && err.step === 'V3');
  } finally {
    Buffer.prototype.indexOf = real;
  }
  assert.ok(walks <= 2 * (2 * 80000 + 100), `rows read ${walks} times for 2 saves (4 walks of 80,000 rows each before)`);
});
