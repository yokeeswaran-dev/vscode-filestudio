// CSV tools (0.2.5, src/renderers/sheet.ts `// ----- csvTool`): duplicate / move rows and columns, remove duplicate rows,
// change text, split and join columns. Exact bytes for the special cases, and a seeded comparison with a plain array model.
'use strict';
const { test } = require('node:test');
const assert = require('node:assert/strict');
const S = require('../.out/sheet.js');

function run(text, op, opts = {}) {
  const idx = S.indexCsv(text, opts.delimiter ?? ',', !!opts.collapse);
  const edits = S.planCsvEdit(text, idx, S.csvQuotePolicy(text, idx), opts.eol ?? '\n', { kind: 'csvTool', sheetId: 'csv', op });
  let out = text;
  for (const e of [...edits].reverse()) out = out.slice(0, e.start) + e.text + out.slice(e.end);
  // the shifted index is what the next edit plans on
  const again = S.indexCsv(out, idx.delimiter, idx.collapse);
  const shifted = S.shiftCsvIndex(idx, edits, out);
  assert.equal(shifted.count, again.count);
  assert.deepEqual([...shifted.start.subarray(0, again.count)], [...again.start.subarray(0, again.count)]);
  return { out, edits };
}
const out = (text, op, opts) => run(text, op, opts).out;
const blocked = (code) => (e) => e instanceof S.CsvEditBlocked && e.code === code;

test('duplicate rows: raw copies below the block, with quotes, inner line breaks and CRLF', () => {
  assert.equal(out('h,k\r\n"a\r\nb",1\r\nz,2\r\n', { t: 'dupRows', at: 1, count: 1 }, { eol: '\r\n' }), 'h,k\r\n"a\r\nb",1\r\n"a\r\nb",1\r\nz,2\r\n');
  assert.equal(out('h\n1\n2', { t: 'dupRows', at: 1, count: 2 }), 'h\n1\n2\n1\n2', 'no final line break before, none after');
  assert.equal(out('h\n1\n', { t: 'dupRows', at: 1, count: 9 }), 'h\n1\n1\n', 'only rows that exist');
  assert.deepEqual(run('h\n1\n', { t: 'dupRows', at: 5, count: 1 }).edits, []);
});

test('move rows: records of different length, blank lines, the last row without a line break', () => {
  assert.equal(out('h,k\n1\n2,"x,y",3\n4,5', { t: 'moveRows', at: 3, count: 1, to: 1 }), 'h,k\n4,5\n1\n2,"x,y",3');
  assert.equal(out('h\na\nb\nc\n', { t: 'moveRows', at: 1, count: 2, to: 2 }), 'h\nc\na\nb\n');
  assert.equal(out('h\n\nb', { t: 'moveRows', at: 1, count: 1, to: 2 }), 'h\nb\n\n', 'a blank row at the end keeps its line break, so it stays a row');
  assert.throws(() => out('h\na\n', { t: 'moveRows', at: 1, count: 1, to: 2 }), /below the last row/);
});

test('move and duplicate columns keep the quotes; short records are filled only where a value moves out', () => {
  assert.equal(out('a,b,c\n"1",2,"x, y"\n7\n8,9\n\n', { t: 'moveCols', at: 2, count: 1, to: 0 }), 'c,a,b\n"x, y","1",2\n,7\n,8,9\n\n');
  assert.equal(out('a,b,c\n1\n', { t: 'moveCols', at: 1, count: 1, to: 2 }), 'a,c,b\n1\n', 'a record that ends before the block is not touched');
  assert.equal(out('a,b\n1,"2"\n3\n', { t: 'dupCols', at: 1, count: 1 }), 'a,b,b\n1,"2","2"\n3\n');
  assert.equal(out('a,b,c\n1,2,3\n', { t: 'dupCols', at: 0, count: 2 }), 'a,b,a,b,c\n1,2,1,2,3\n');
});

test('remove duplicate rows: compares values, keeps the first and every blank row', () => {
  assert.equal(out('n,q\na,1\n"a","1"\nb,2\n\na,1,\n\nb,2', { t: 'dedupe' }), 'n,q\na,1\nb,2\n\n\n', 'the last kept row is blank, so its line break stays');
  assert.equal(out('n\na\na\na', { t: 'dedupe' }), 'n\na');
  assert.equal(out('n\nA\na\n', { t: 'dedupe' }), 'n\nA\na\n', 'upper and lower case are different values');
  const text = 'a,b\n1,2\n1,2\n';
  assert.deepEqual(S.csvDuplicateRows(text, S.indexCsv(text, ',', false)), [2]);
});

test('change text: only cells that change are written', () => {
  const ranges = [{ r0: 1, c0: 0, r1: 2000000, c1: 1 }];
  const r = run('N , M\n x ,y\nok,"q "\n', { t: 'text', ranges, how: 'trim' });
  assert.equal(r.out, 'N , M\nx,y\nok,q\n');
  assert.equal(r.edits.length, 2);
  assert.equal(out('straße,"ab"\n', { t: 'text', ranges: [{ r0: 0, c0: 0, r1: 0, c1: 0 }], how: 'upper' }), 'STRASSE,"ab"\n');
  assert.equal(out('AB,CD\n', { t: 'text', ranges: [{ r0: 0, c0: 1, r1: 0, c1: 1 }], how: 'lower' }), 'AB,cd\n');
});

test('split a column: later columns stay in line, the others keep their text; the separator can be the delimiter', () => {
  assert.equal(out('name,age\nAnn Lee,3\n"Bo",4\nCy A Fox,5\nshort\n', { t: 'splitCol', col: 0, sep: ' ' }), 'name,,,age\nAnn,Lee,,3\n"Bo",,,4\nCy,A,Fox,5\nshort,,\n');
  assert.equal(out('k,v\n1,"a,b"\n2\n', { t: 'splitCol', col: 1, sep: ',' }), 'k,v,\n1,a,b\n2\n');
  assert.deepEqual(run('a,b\n1,2\n', { t: 'splitCol', col: 0, sep: ';' }).edits, []);
  assert.throws(() => out(`a\n${'x '.repeat(2000)}\n`, { t: 'splitCol', col: 0, sep: ' ' }), blocked('tooLarge'));
});

test('join columns: empty values are left out; a joined value that holds the delimiter gets quotes', () => {
  assert.equal(out('a,b,c,d\nx,y,z,1\nx,,z,2\n"p",,,3\nq\n', { t: 'joinCols', at: 0, count: 3, sep: ', ' }), '"a, b, c",d\n"x, y, z",1\n"x, z",2\n"p",3\nq\n');
  assert.equal(out('a,b\n,', { t: 'joinCols', at: 0, count: 2, sep: '-' }), 'a-b\n""', 'a last row that becomes empty stays a row');
});

test('space-separated: rows work, columns are refused with the reason', () => {
  const opts = { delimiter: ' ', collapse: true };
  assert.equal(out('a  b\n1    2\n', { t: 'dupRows', at: 1, count: 1 }, opts), 'a  b\n1    2\n1    2\n');
  assert.equal(out('a  b\n1    x\n', { t: 'text', ranges: [{ r0: 1, c0: 1, r1: 1, c1: 1 }], how: 'upper' }, opts), 'a  b\n1    X\n');
  for (const op of [{ t: 'dupCols', at: 0, count: 1 }, { t: 'moveCols', at: 0, count: 1, to: 1 }, { t: 'splitCol', col: 0, sep: 'x' }, { t: 'joinCols', at: 0, count: 2, sep: '' }]) {
    assert.throws(() => out('a  b\n', op, opts), blocked('spaceColumns'));
  }
});

test('an edit that would make a sep= line, or a quote that never closes, is refused', () => {
  assert.throws(() => out('a\nsep=;\n', { t: 'moveRows', at: 1, count: 1, to: 0 }), blocked('sepLine'));
  assert.throws(() => out('a\n"b\n', { t: 'dedupe' }), blocked('unclosedQuote'));
});

test('seeded: every tool gives the same rows as a plain array model', () => {
  let seed = 7;
  const rnd = (n) => ((seed = (seed * 1103515245 + 12345) & 0x7fffffff) >>> 8) % n;
  const VALUES = ['', '', 'a', 'B c', ' x ', '1', 'a,b', 'q"q', 'l1\nl2', 'é-Z', 'a-b-c'];
  const enc = (v) => (/[",\n]/.test(v) || rnd(4) === 0 ? `"${v.replace(/"/g, '""')}"` : v);
  const norm = (rows) => rows.map((r) => { const o = [...r]; while (o.length && o[o.length - 1] === '') o.pop(); return o; });
  const blank = (r) => r.length === 1 && r[0] === '';
  for (let k = 0; k < 4000; k++) {
    const text0 = Array.from({ length: 1 + rnd(6) }, () => Array.from({ length: 1 + rnd(5) }, () => enc(VALUES[rnd(VALUES.length)])).join(',')).join('\n') + (rnd(2) ? '\n' : '');
    const idx = S.indexCsv(text0, ',', false);
    const rows = Array.from({ length: idx.count }, (_, r) => S.decodeCsvRecord(text0, idx, r));
    if (!rows.length) continue;
    const at = rnd(rows.length), count = 1 + rnd(rows.length - at), c = rnd(4), cc = 1 + rnd(3), to = rnd(5);
    const pad = (r, n) => [...r, ...Array(Math.max(0, n - r.length)).fill('')];
    const ops = [
      [{ t: 'dupRows', at, count }, () => [...rows.slice(0, at + count), ...rows.slice(at)]],
      [{ t: 'moveRows', at, count, to: rnd(rows.length - count + 1) }, (op) => { const o = [...rows]; o.splice(op.to, 0, ...o.splice(at, count)); return o; }],
      [{ t: 'dupCols', at: c, count: cc }, () => rows.map((r) => { const p = pad(r, c + cc); return [...p.slice(0, c + cc), ...p.slice(c)]; })],
      [{ t: 'moveCols', at: c, count: cc, to }, () => rows.map((r) => { const p = pad(r, Math.max(c, to) + cc); p.splice(to, 0, ...p.splice(c, cc)); return p; })],
      [{ t: 'text', ranges: [{ r0: at, r1: at + count - 1, c0: c, c1: c + cc }], how: 'trim' }, () => rows.map((r, i) => r.map((v, j) => (i >= at && i < at + count && j >= c && j <= c + cc ? v.trim() : v)))],
      [{ t: 'joinCols', at: c, count: cc + 1, sep: '-' }, () => rows.map((r) => { const o = [...r]; const cut = o.splice(c, cc + 1); return cut.length ? [...o.slice(0, c), cut.filter((v) => v !== '').join('-'), ...o.slice(c)] : r; })],
      [{ t: 'splitCol', col: c, sep: '-' }, () => { const w = Math.max(...rows.map((r) => (r[c] ?? '').split('-').length)); return rows.map((r) => (r.length > c && !blank(r) ? [...r.slice(0, c), ...pad(r[c].split('-'), w), ...r.slice(c + 1)] : r)); }],
      [{ t: 'dedupe' }, () => { const seen = new Set(); return rows.filter((r) => { const key = JSON.stringify(norm([r])[0]); if (key === '[]') return true; if (seen.has(key)) return false; return !!seen.add(key); }); }],
    ];
    const [op, model] = ops[rnd(ops.length)];
    const text1 = out(text0, op);
    const got = S.indexCsv(text1, ',', false);
    assert.deepEqual(norm(Array.from({ length: got.count }, (_, r) => S.decodeCsvRecord(text1, got, r))), norm(model(op)), `${JSON.stringify(op)} on ${JSON.stringify(text0)}`);
  }
});

test('300,000 rows: every tool stays fast', () => {
  const text = 'id,name,note\n' + Array.from({ length: 300_000 }, (_, i) => `${i % 200_000},Ann Lee,"a, b"\n`).join('');
  const t0 = performance.now();
  for (const op of [{ t: 'moveRows', at: 100, count: 1, to: 101 }, { t: 'moveCols', at: 0, count: 1, to: 1 }, { t: 'splitCol', col: 1, sep: ' ' }, { t: 'dedupe' }]) {
    const idx = S.indexCsv(text, ',', false);
    S.planCsvEdit(text, idx, S.csvQuotePolicy(text, idx), '\n', { kind: 'csvTool', sheetId: 'csv', op });
  }
  const ms = performance.now() - t0;
  assert.ok(ms < 8000, `${ms.toFixed(0)} ms`);
});

test('number the rows: a new first column; the header, blank lines, quotes and a file without a header', () => {
  assert.equal(out('n,q\r\na,1\r\n\r\n"b\r\nb",2\r\n', { t: 'number', header: true }, { eol: '\r\n' }), 'No.,n,q\r\n1,a,1\r\n\r\n2,"b\r\nb",2\r\n');
  assert.equal(out('a;1\nb', { t: 'number', header: false }, { delimiter: ';' }), '1;a;1\n2;b');
  assert.deepEqual(run('\n\n', { t: 'number', header: true }).edits, []);
  assert.throws(() => run('a  b\n', { t: 'number', header: true }, { delimiter: ' ', collapse: true }), blocked('spaceColumns'));
});

test('fill empty cells: with the value above, never from row 1; short rows are made longer, blank lines stay', () => {
  const all = [{ r0: 0, c0: 0, r1: 99, c1: 99 }];
  const fill = (text, ranges = all, value, opts) => out(text, { t: 'text', ranges, how: 'fill', ...(value === undefined ? {} : { value }) }, opts);
  assert.equal(fill('h,k\n,1\na,\n,"2, 3"\n\nb\n,\n'), 'h,k\n,1\na,1\na,"2, 3"\n\nb,"2, 3"\nb,"2, 3"\n');
  assert.equal(fill('h,k\na,1\n,\n,\n', [{ r0: 2, c0: 0, r1: 2, c1: 0 }]), 'h,k\na,1\na,\n,\n', 'the value above the selection');
  assert.equal(fill('h,k\n,\n', [{ r0: 1, c0: 0, r1: 1, c1: 1 }]), 'h,k\n,\n');
  assert.equal(fill('h\na\n\n\nb\n'), 'h\na\na\na\nb\n', 'one column: a blank line is an empty cell');
  assert.equal(fill('h,k\n,1\nb\n\n', all, 'x, y'), 'h,k\n"x, y",1\nb,"x, y"\n\n');
  assert.equal(fill('h,k\r\n,1\r\n', all, 'x\ny', { eol: '\r\n' }), 'h,k\r\n"x\r\ny",1\r\n');
  assert.deepEqual(run('h,k\n1,2\n', { t: 'text', ranges: all, how: 'fill', value: 'x' }).edits, []);
});

test('fill empty cells: with a filter on, the value above is the one of a shown row, and hidden rows stay', () => {
  const text = 'h,k\na,1\nb,2\n,1\n,2\n,1\n';
  const idx = S.indexCsv(text, ',');
  const fill = (ranges, hidden) => {
    let out = text;
    for (const e of [...S.planCsvEdit(text, idx, S.csvQuotePolicy(text, idx), '\n', { kind: 'csvTool', sheetId: 'csv', op: { t: 'text', ranges, how: 'fill' } }, hidden)].reverse()) out = out.slice(0, e.start) + e.text + out.slice(e.end);
    return out;
  };
  const one = [{ r0: 3, c0: 0, r1: 3, c1: 0 }];
  assert.equal(fill(one), 'h,k\na,1\nb,2\nb,1\n,2\n,1\n');
  assert.equal(fill(one, [[2, 3], [4, 5]]), 'h,k\na,1\nb,2\na,1\n,2\n,1\n');
  assert.equal(fill([{ r0: 2, c0: 0, r1: 5, c1: 0 }], [[2, 3], [4, 5]]), 'h,k\na,1\nb,2\na,1\n,2\na,1\n');
});

test('move cells: the old cells get empty, the new ones are replaced; overlap, short rows, past the end, line breaks', () => {
  const move = (text, from, r, c) => {
    const idx = S.indexCsv(text, ',');
    const rows = Array.from({ length: idx.count }, (_, k) => S.decodeCsvRecord(text, idx, k));
    const edits = S.planCsvEdit(text, idx, S.csvQuotePolicy(text, idx), '\n', { kind: 'setCells', sheetId: 'csv', cells: S.csvMoveCells(rows, { kind: 'moveCells', sheetId: 'csv', from, r, c }) });
    let out = text;
    for (const e of [...edits].reverse()) out = out.slice(0, e.start) + e.text + out.slice(e.end);
    return out;
  };
  const g = (r0, c0, r1, c1) => ({ r0, c0, r1, c1 });
  assert.equal(move('a,b,c\n1,2,3\n', g(0, 0, 0, 0), 1, 2), ',b,c\n1,2,a\n');
  assert.equal(move('a,b,c\n1,2,3\n', g(0, 0, 1, 1), 0, 1), ',a,b\n,1,2\n', 'overlap to the right');
  assert.equal(move('a\nb\nc\n', g(1, 0, 2, 0), 0, 0), 'b\nc\n\n', 'overlap up');
  assert.equal(move('a,,c\n1,2,3\n', g(0, 0, 0, 1), 1, 0), ',,c\na,,3\n', 'an empty cut cell empties the cell it lands on');
  assert.equal(move('a,b\n"x, ""y""\nz",2\n', g(1, 0, 1, 0), 3, 2), 'a,b\n,2\n,\n,,"x, ""y""\nz"\n');
  assert.equal(move('a,b\n1\n', g(1, 1, 5, 4), 0, 1), 'a,\n1\n', 'cells that are not there');
  assert.throws(() => S.csvMoveCells([['a']], { from: g(0, 0, 999_999_999, 50), r: 1, c: 0 }), /too large/);
});

test('fill empty cells: a result that is too large is refused before it is built', () => {
  const text = `${'a,'.repeat(200)}a\n`.repeat(1) + `${','.repeat(200)}\n`.repeat(3000);
  assert.throws(() => run(text, { t: 'text', ranges: [{ r0: 0, c0: 0, r1: 9999, c1: 999 }], how: 'fill', value: 'x'.repeat(1000) }), blocked('tooLarge'));
});

test('fill empty cells: short rows that would become very long are refused before they are built', () => {
  const t0 = performance.now();
  const text = `${','.repeat(2000)}x\n${'1\n'.repeat(60_000)}`;
  assert.throws(() => run(text, { t: 'text', ranges: [{ r0: 1, c0: 2000, r1: 99_999, c1: 2000 }], how: 'fill', value: 'z' }), blocked('tooLarge'));
  const ms = performance.now() - t0;
  assert.ok(ms < 4000, `${ms.toFixed(0)} ms`);
});
