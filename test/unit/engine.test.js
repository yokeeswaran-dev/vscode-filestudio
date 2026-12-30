// src/renderers/engine.ts: the shape check of ops, and the host's own check of a built file.
'use strict';
const { test } = require('node:test');
const assert = require('node:assert/strict');
const fs = require('node:fs');
const path = require('node:path');
const { engineOpShape, checkEngineBuild, ENGINE_LIMITS } = require('../.out/engine.js');
const { parseZip, writeZip } = require('../.out/sheet.js');

const DOCX = fs.readFileSync(path.join(__dirname, '..', 'samples', 'sample.docx'));
const PDF = fs.readFileSync(path.join(__dirname, '..', 'samples', 'sample.pdf'));
const reason = (raw) => engineOpShape(raw).reason;
const build = async (changes, added = []) => (await writeZip(parseZip(DOCX), new Map(changes), { added })).bytes;
const parts = (p = {}) => ({ changed: [], added: [], removed: [], ...p });
const X = [Buffer.from('<x/>')];

test('engineOpShape copies plain data, keeps Uint8Array and drops undefined fields', () => {
  const picture = new Uint8Array([1, 2, 3]);
  const { ok, op } = engineOpShape({ kind: 'a', n: 1.5, list: [null, true, { t: 'x' }], picture, none: undefined });
  assert.equal(ok, true);
  assert.deepEqual(op, { kind: 'a', n: 1.5, list: [null, true, { t: 'x' }], picture });
  assert.notEqual(op.picture, picture);
});

test('engineOpShape refuses wrong types and sizes', () => {
  const nested = (n) => (n ? { x: nested(n - 1) } : {});
  const cycle = { kind: 'a' };
  cycle.self = cycle;
  for (const raw of [undefined, null, 'x', [], new Uint8Array(1), {}, { kind: '' }, { kind: 5 }, { kind: 'a', f() {} }, { kind: 'a', d: new Date() }, { kind: 'a', m: new Map() }, { kind: 'a', n: Infinity }, { kind: 'a', l: [, 1] }, JSON.parse('{"kind":"a","__proto__":{"y":1}}')]) {
    assert.match(reason(raw), /could not read/);
  }
  assert.match(reason({ kind: 'a', t: '\udc00' }), /surrogate/);
  assert.match(reason({ kind: 'a', t: 'x'.repeat(ENGINE_LIMITS.chars) }), /4 million/);
  assert.match(reason({ kind: 'a', p: [new Uint8Array(ENGINE_LIMITS.bytes), new Uint8Array(1)] }), /32 MB/);
  assert.match(reason({ kind: 'a', l: new Array(ENGINE_LIMITS.nodes).fill(0) }), /too large/);
  assert.match(reason({ kind: 'a', n: nested(20) }), /too large/);
  assert.match(reason(cycle), /too large/);
});

test('checkEngineBuild (zip): only the named parts may differ', async () => {
  const doc = 'word/document.xml';
  const added = [{ name: 'word/media/new.png', parts: X }];
  await checkEngineBuild('docx', DOCX, { bytes: DOCX, parts: parts() });
  await checkEngineBuild('docx', DOCX, { bytes: await build([[doc, X]], added), parts: parts({ changed: [doc], added: ['word/media/new.png'] }) });
  await checkEngineBuild('docx', DOCX, { bytes: await build([['word/styles.xml', null]]), parts: parts({ removed: ['word/styles.xml'] }) });
  await assert.rejects(checkEngineBuild('docx', DOCX, { bytes: await build([[doc, X]]), parts: parts() }), /document\.xml changed/);
  await assert.rejects(checkEngineBuild('docx', DOCX, { bytes: await build([], added), parts: parts() }), /new\.png was added/);
  await assert.rejects(checkEngineBuild('docx', DOCX, { bytes: await build([['word/styles.xml', null]]), parts: parts() }), /styles\.xml is missing/);
  await assert.rejects(checkEngineBuild('docx', DOCX, { bytes: DOCX, parts: parts({ removed: [doc] }) }), /should be gone/);
  await assert.rejects(checkEngineBuild('docx', DOCX, { bytes: Buffer.from('no zip'), parts: parts() }));
  await assert.rejects(checkEngineBuild('docx', DOCX, { bytes: DOCX, incremental: true }));
});

test('checkEngineBuild (pdf): an incremental save keeps every old byte at the start', async () => {
  const longer = Buffer.concat([PDF, Buffer.from('more')]);
  await checkEngineBuild('pdf', PDF, { bytes: longer, incremental: true });
  const other = Buffer.from(longer);
  other[2000] ^= 1;
  await checkEngineBuild('pdf', PDF, { bytes: other, incremental: false });
  await assert.rejects(checkEngineBuild('pdf', PDF, { bytes: other, incremental: true }), /original content/);
  await assert.rejects(checkEngineBuild('pdf', PDF, { bytes: PDF.subarray(0, 3000), incremental: true }), /original content/);
  await assert.rejects(checkEngineBuild('pdf', PDF, { bytes: Buffer.from('nothing'), incremental: false }), /not a PDF/);
});
