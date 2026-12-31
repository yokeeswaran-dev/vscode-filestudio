// CSV view tools (0.2.5, src/renderers/csv-tools.ts): sort by several columns, the column filter, the facts of a column, and
// the table as .xlsx, JSON and a Markdown table (each read back with the real reader of that format).
'use strict';
const { test } = require('node:test');
const assert = require('node:assert/strict');
const S = require('../.out/sheet.js');
const C = require('../.out/csv-tools.js');
const M = require('../.out/markdown.js');

const text = (bytes) => new TextDecoder().decode(bytes);
function sort(source, keys, header = true, eol = '\n') {
  const idx = S.indexCsv(source, ',', false);
  const edits = S.planCsvEdit(source, idx, S.csvQuotePolicy(source, idx), eol, { kind: 'csvTool', sheetId: 'csv', op: { t: 'sort', keys, header } });
  let out = source;
  for (const e of [...edits].reverse()) out = out.slice(0, e.start) + e.text + out.slice(e.end);
  return out;
}

test('sort by several columns: each key has its own order, blanks last, equal rows keep their order, bytes of a record stay', () => {
  const csv = 'n,q,x\nb,2,1\n"a",10,2\nb,1,3\na,9,4\n,5,5\nA,10,6\n';
  assert.equal(sort(csv, [{ col: 0, desc: false }, { col: 1, desc: true }]), 'n,q,x\n"a",10,2\nA,10,6\na,9,4\nb,2,1\nb,1,3\n,5,5\n');
  assert.equal(sort(csv, [{ col: 0, desc: true }, { col: 1, desc: false }]), 'n,q,x\nb,1,3\nb,2,1\na,9,4\n"a",10,2\nA,10,6\n,5,5\n');
  assert.equal(sort('b\na\n', [{ col: 0, desc: false }], false), 'a\nb\n', 'without a header row 1 is sorted too');
  assert.equal(sort('h\nb\r\n"a\r\nc"', [{ col: 0, desc: false }], true, '\r\n'), 'h\n"a\r\nc"\r\nb');
  assert.equal(sort('h\na\nb\n', [{ col: 0, desc: false }, { col: 7, desc: false }]), 'h\na\nb\n');
});

test('one key gives the same as the Sort A to Z of the menu (seeded)', () => {
  let seed = 7;
  const rnd = (n) => (seed = (seed * 48271) % 2147483647) % n;
  for (let k = 0; k < 200; k++) {
    const csv = `h,i\n${Array.from({ length: 1 + rnd(9) }, () => `${['', 'a', 'B', '10', '9', '"x,y"', ' '][rnd(7)]},${rnd(3)}`).join('\n')}\n`;
    const idx = S.indexCsv(csv, ',', false);
    const desc = !!rnd(2);
    const plain = S.planCsvEdit(csv, idx, S.csvQuotePolicy(csv, idx), '\n', { kind: 'sort', sheetId: 'csv', range: { r0: 0, c0: 0, r1: 99, c1: 1 }, key: 0, desc, header: true });
    const tool = S.planCsvEdit(csv, idx, S.csvQuotePolicy(csv, idx), '\n', { kind: 'csvTool', sheetId: 'csv', op: { t: 'sort', keys: [{ col: 0, desc }], header: true } });
    assert.deepEqual(tool, plain);
  }
});

test('filter: keep and drop, case and outer spaces do not matter, several columns are AND, row 1 stays', () => {
  const rows = [['n', 'q'], ['a', '1'], ['A ', '2'], ['b', '1'], [], ['c', '1']];
  const col = (keep, ...t) => ({ keep, texts: new Set(t.map(C.csvFilterKey)) });
  assert.deepEqual(C.csvHiddenRows(rows, 6, new Map([[0, col(true, 'a')]])), [[3, 6]]);
  assert.deepEqual(C.csvHiddenRows(rows, 6, new Map([[0, col(false, 'a')]])), [[1, 3]]);
  assert.deepEqual(C.csvHiddenRows(rows, 6, new Map([[0, col(true, 'a')], [1, col(true, '1')]])), [[2, 6]]);
  assert.deepEqual(C.csvHiddenRows(rows, 6, new Map([[0, col(true, '')]])), [[1, 4], [5, 6]], 'a missing field is a blank');
  const list = C.csvColumnValues([['h'], ['b'], ['10'], ['9'], [''], ['B'], ['a']], 7, 0, ',', 100);
  assert.deepEqual(list, { values: [{ text: '9', count: 1 }, { text: '10', count: 1 }, { text: 'a', count: 1 }, { text: 'b', count: 2 }, { text: '', count: 1 }] });
  assert.equal(C.csvColumnValues([['h'], ['b'], ['a']], 3, 0, ',', 1).truncated, true);
});

test('facts: counts, different values, sums without rounding noise, the shown rows of a filter', () => {
  const rows = [['h'], ...Array.from({ length: 10 }, () => ['0.1']), ['x'], [' '], [], ['-3'], ['50%']];
  const f = C.csvColumnFacts(rows, rows.length, 0, ',');
  assert.deepEqual(f, { rows: 15, filled: 13, empty: 2, unique: 4, numbers: 12, sum: -1.5, avg: -0.125, min: -3, max: 0.5 });
  assert.deepEqual(C.csvColumnFacts(rows, rows.length, 0, ',', [[1, 11], [12, 16]]), { rows: 1, shownOnly: true, filled: 1, empty: 0, unique: 1, numbers: 0 });
  assert.equal(C.csvColumnFacts([['h'], ['1,5'], ['1.000']], 3, 0, ';').sum, 1001.5, 'decimal comma of a ; file');
  assert.deepEqual(C.csvColumnFacts([['h']], 1, 5, ','), { rows: 0, filled: 0, empty: 0, unique: 0, numbers: 0 });
});

test('xlsx: what becomes a number, with the look of the file; codes, dates and formulas stay text', async () => {
  const num = (t, d = ',') => C.csvExcelNumber(t, d);
  assert.deepEqual(num('12'), { v: 12, fmt: '' });
  assert.deepEqual(num('1.50'), { v: 1.5, fmt: '0.00' });
  assert.deepEqual(num('-0.25'), { v: -0.25, fmt: '' });
  assert.deepEqual(num('1,234.50'), { v: 1234.5, fmt: '#,##0.00' });
  assert.deepEqual(num('12.5%'), { v: 0.125, fmt: '0.0%' });
  assert.deepEqual(num('1.234,5', ';'), { v: 1234.5, fmt: '#,##0.0' });
  assert.deepEqual(num('0'), { v: 0, fmt: '' });
  for (const t of ['007', '+49', '1E5', '1234567890123456', '2024-01-02', '=1+1', '', 'a', '.5']) assert.equal(num(t), undefined, t);

  const rows = [['7', 'x'], ['007', '=1+1'], ['1.50', 'a\r\nb <&> "é😀" _x0041_ \u000b!'], ['', ' sp '], ['12.5%']];
  const bytes = await C.exportCsv('xlsx', rows, 5, ',', "O'Neil: a/b");
  const model = S.workbookToModel(await S.loadWorkbook(bytes));
  const meta = model.getMeta().sheets;
  assert.deepEqual(meta.map((s) => s.name), ["O'Neil  a b"]);
  const cells = model.getRows(0, 0, 9).rows.flatMap((row) => row.cells.map((c) => [row.r, c.c, c.t, c.v, c.w ?? null]));
  const value = (r, c) => cells.find((x) => x[0] === r && x[1] === c);
  assert.deepEqual(value(0, 0).slice(2, 4), ['s', '7'], 'the header stays text');
  assert.deepEqual(value(1, 0).slice(2, 4), ['s', '007']);
  assert.deepEqual(value(1, 1).slice(2, 4), ['s', '=1+1']);
  assert.deepEqual(value(2, 0).slice(2), ['n', 1.5, '1.50']);
  assert.equal(value(2, 1)[3].replace('\r', ''), 'a\nb <&> "é😀" _x0041_ \u000b!');
  assert.equal(value(3, 1)[3], ' sp ');
  assert.deepEqual(value(4, 0).slice(2), ['n', 0.125, '12.5%']);
});

test('xlsx: a table Excel cannot hold is refused with the reason', async () => {
  const refuse = (rows, re) => assert.rejects(C.exportCsv('xlsx', rows, rows.length, ',', 's'), (e) => e instanceof C.CsvExportError && re.test(e.message));
  await refuse([['h'], ['x'.repeat(32768)]], /32,767 characters; A2 has 32,768/);
  await refuse([[...new Array(16384).fill(''), 'x']], /16,384 columns/);
  const many = new Array(1048577).fill(['1']);
  await refuse(many, /1,048,576 rows/);
  await refuse([['', '']], /no values/);
  assert.ok((await C.exportCsv('xlsx', [['h']], 1, ',', 'History')).length > 0);
});

test('json: names from row 1, one type for each column, text and numbers come back the same', async () => {
  const rows = [['id', 'price', '', 'id', '__proto__'], ['007', '1.50', 'x', '1', 'a"\\\n\u2028'], ['8', '', 'y'], ['', ' '], ['9', '-3', '10%', '2', '', 'extra']];
  const out = JSON.parse(text(await C.exportCsv('json', rows, 5, ',', 's')));
  assert.deepEqual(out.map((o) => Object.entries(o)), [
    [['id', '007'], ['price', 1.5], ['Column C', 'x'], ['id (2)', 1], ['__proto__', 'a"\\\n\u2028'], ['Column F', '']],
    [['id', '8'], ['price', null], ['Column C', 'y'], ['id (2)', null], ['__proto__', ''], ['Column F', '']],
    [['id', '9'], ['price', -3], ['Column C', '10%'], ['id (2)', 2], ['__proto__', ''], ['Column F', 'extra']],
  ]);
  assert.deepEqual(JSON.parse(text(await C.exportCsv('json', [['h']], 1, ',', 's'))), []);
  assert.deepEqual(JSON.parse(text(await C.exportCsv('json', [['h'], ['1,5']], 2, ';', 's'))), [{ h: 1.5 }]);
});

test('markdown: the table reads the same, whatever marks the values hold', async () => {
  const cells = ['a|b', '*x*', '_y_ a_b', '<b>&amp;</b>', '`c`', 'C:\\new\\', '[l](u)', '~~s~~', '$5 and $6$', '![i](j)', 'one\ntwo', '1. x', ':100: a:tada:b 10:30:45'];
  const md = text(await C.exportCsv('md', [['h', 'n'], ...cells.map((c, i) => [c, String(i)])], cells.length + 1, ',', 's'));
  assert.match(md, /^\| h \| n \|\n\| --- \| ---: \|\n/);
  const { html } = M.renderMarkdown(md);
  const got = [...html.matchAll(/<tr[^>]*>\s*<td[^>]*>([\s\S]*?)<\/td>/g)].map((m) => m[1].replace(/<br ?\/?>/g, '\n').replace(/&lt;/g, '<').replace(/&gt;/g, '>').replace(/&quot;/g, '"').replace(/&amp;/g, '&'));
  assert.deepEqual(got, cells);
  const urls = ['https://a.example/~me/x_(y)', 'http://a.example/a:b:c?x=$1&y=$2'];
  const links = M.renderMarkdown(text(await C.exportCsv('md', [['h'], ...urls.map((u) => [u])], 3, ',', 's'))).html;
  assert.deepEqual([...links.matchAll(/>(http[^<]*)<\/a>/g)].map((m) => m[1].replace(/&amp;/g, '&')), urls);
});

test('300,000 rows: filter, facts and every format stay fast and give the event loop back', { timeout: 60_000 }, async () => {
  const rows = [['name', 'n', 'd'], ...Array.from({ length: 300_000 }, (_, i) => [`name ${i % 1000}`, String(i / 4), '2024-01-02'])];
  let pauses = 0;
  const start = Date.now();
  C.csvHiddenRows(rows, rows.length, new Map([[0, { keep: true, texts: new Set(['NAME 1']) }]]));
  C.csvColumnFacts(rows, rows.length, 1, ',');
  for (const f of ['xlsx', 'json', 'md']) assert.ok((await C.exportCsv(f, rows, rows.length, ',', 's', async () => void pauses++)).length > 1e6);
  assert.ok(pauses >= 180);
  assert.ok(Date.now() - start < 30_000, `${Date.now() - start} ms`);
});

test('filter values: a cut list is the start of the whole list, in the same order', () => {
  const rows = [['h'], ...Array.from({ length: 500 }, (_, i) => [['Zoë', 'zoe', 'Ab ', '', '-3', '12', '1.5'][i % 7] + (i % 3 ? String((i * 37) % 101) : '')])];
  const all = C.csvColumnValues(rows, rows.length, 0, ',', 10000);
  assert.equal(all.truncated, undefined);
  for (const max of [1, 2, 7, 50]) {
    const cut = C.csvColumnValues(rows, rows.length, 0, ',', max);
    assert.deepEqual(cut, { values: all.values.slice(0, max), truncated: true });
  }
});

test('JSON and Markdown: the first look at the columns lets the host do other work too', async () => {
  const rows = [['h'], ...Array.from({ length: 20000 }, (_, i) => [String(i)])];
  for (const format of ['json', 'md']) {
    let pauses = 0;
    await C.exportCsv(format, rows, rows.length, ',', 's', async () => void pauses++);
    assert.equal(pauses, 8, format);
  }
});
