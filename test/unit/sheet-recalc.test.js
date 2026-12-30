// (v0.2.5) RECALC section of src/renderers/sheet.ts: evaluator, functions, dependency graph and engine.
// helpers/recalc-excel.json holds the values real Excel gave for the formulas (made by a generator outside the repo).
// A wrong value is worse than no value: every formula must give Excel's value or be marked 'unsupported'.
'use strict';
const { test } = require('node:test');
const assert = require('node:assert/strict');
const fs = require('fs');
const path = require('path');
const { execFileSync } = require('child_process');

const S = require('../.out/sheet.js');
const FIXTURE = JSON.parse(fs.readFileSync(path.join(__dirname, 'helpers', 'recalc-excel.json'), 'utf8'));

function at(addr) {
  const m = /^([A-Z]+)(\d+)$/.exec(addr);
  let c = 0;
  for (const ch of m[1]) c = c * 26 + ch.charCodeAt(0) - 64;
  return { r: Number(m[2]) - 1, c: c - 1 };
}
const letters = (c) => (c < 26 ? '' : letters(Math.floor(c / 26) - 1)) + String.fromCharCode(65 + (c % 26));
const val = (v) => (v && typeof v === 'object' ? S.CalcError.of(v.e) : v);
const show = (v) => (v instanceof S.CalcError ? v.code : v);

/** A small workbook in memory. Cells: value, '=formula', or { f, v, flags } (v = stored result). */
class Book {
  constructor(sheets, o = {}) {
    this.names = Object.keys(sheets);
    this.defined = o.names ?? {};
    this.date1904 = !!o.date1904;
    this.hidden = o.hidden ?? {};
    this.values = new Map(); // key -> value; undefined = result not known
    this.formulas = new Map(); // key -> { text, flags }
    this.used = this.names.map(() => ({ rows: 0, cols: 0 }));
    this.names.forEach((name) => Object.entries(sheets[name]).forEach(([a, v]) => this.put(`${name}!${a}`, v)));
    this.engine = new S.CalcEngine(this);
  }
  key(addr) {
    const i = addr.lastIndexOf('!');
    const { r, c } = at(addr.slice(i + 1));
    return S.calcKey(i < 0 ? 0 : this.names.indexOf(addr.slice(0, i)), r, c);
  }
  put(addr, v) {
    const key = this.key(addr);
    const { sheet, r, c } = S.calcKeyCell(key);
    this.used[sheet].rows = Math.max(this.used[sheet].rows, r + 1);
    this.used[sheet].cols = Math.max(this.used[sheet].cols, c + 1);
    const f = typeof v === 'string' && v.startsWith('=') ? { f: v.slice(1) } : v && typeof v === 'object' && 'f' in v ? v : null;
    if (f) this.formulas.set(key, { text: f.f, flags: f.flags ?? 0 });
    else this.formulas.delete(key);
    this.values.set(key, f ? val(f.v) : val(v));
    return key;
  }
  // CalcSource
  cellOf(key) {
    const { sheet, r, c } = S.calcKeyCell(key);
    return { sheet, r, c, ...this.formulas.get(key) };
  }
  *formulaCells() {
    for (const key of this.formulas.keys()) yield this.cellOf(key);
  }
  value(sheet, r, c) {
    const key = S.calcKey(sheet, r, c);
    return this.values.has(key) ? this.values.get(key) : null;
  }
  extent(sheet) {
    return this.used[sheet];
  }
  sheetIndex(name) {
    const i = this.names.findIndex((n) => n.toLowerCase() === name.toLowerCase());
    return i < 0 ? undefined : i;
  }
  name(name, sheet) {
    const own = this.defined[`${this.names[sheet]}!${name}`] ?? this.defined[name];
    return own;
  }
  hiddenRow(sheet, r) {
    return this.hidden[`${this.names[sheet]}!${r + 1}`];
  }
  /** Edits cells, recalculates, stores the results. */
  async edit(cells, o) {
    const removed = [];
    const added = [];
    const changed = Object.entries(cells).map(([a, v]) => {
      const key = this.key(a);
      if (this.formulas.has(key)) removed.push(key);
      this.put(a, v);
      if (this.formulas.has(key)) added.push(this.cellOf(key));
      return key;
    });
    this.engine.update(removed, added);
    const out = await this.engine.recalc(changed, o);
    const got = {};
    for (const x of out.results) {
      if (!x.calc) this.values.set(x.key, x.value);
      else this.values.set(x.key, undefined);
      got[this.addr(x.key)] = x.calc ? `${x.calc}${x.value === undefined ? '' : `:${show(x.value)}`}` : show(x.value);
    }
    return got;
  }
  addr(key) {
    const { sheet, r, c } = S.calcKeyCell(key);
    return `${sheet ? `${this.names[sheet]}!` : ''}${letters(c)}${r + 1}`;
  }
  get(addr) {
    return show(this.values.get(this.key(addr)));
  }
}
/** Results of formulas in the cells H200, H201, ... of an empty sheet F. */
async function calc(list, sheets = {}, o = {}) {
  const book = new Book({ F: {}, ...sheets }, o);
  if (o.now) book.engine.now = o.now;
  const got = await book.edit(Object.fromEntries(list.map((f, i) => [`F!H${200 + i}`, `=${f}`])));
  return list.map((_, i) => got[`H${200 + i}`]);
}
async function check(table, sheets, o) {
  const got = await calc(table.map((x) => x[0]), sheets, o);
  table.forEach(([f, want], i) => assert.ok(same(got[i], want, 13), `${f}: ${got[i]}, not ${want}`));
}

// ----- values against Excel -----

/** Equal; numbers within `digits` digits. */
function same(a, b, digits) {
  if (typeof a !== 'number' || typeof b !== 'number') return a === b;
  return a === b || Math.abs(a - b) <= Math.max(Math.abs(a), Math.abs(b)) * 10 ** -digits;
}

/** Formulas FileStudio does not calculate (they give no value). Everything else in the fixture must match. */
const NOT_CALCULATED = [
  'AGGREGATE(14,6,Data!A1:A10/(Data!A1:A10>4),1)', 'ARABIC("")', 'ARABIC("-X")', 'ARABIC("A")', 'ARABIC("MCMXCIV")', 'ARABIC("xiv")',
  'BINOM.DIST.RANGE(60,0.75,45,50)', 'BINOM.DIST.RANGE(60,0.75,48)', 'CHISQ.TEST({58,35;11,25;10,23},{45.35,47.65;17.56,18.44;16.09,16.91})',
  'CHITEST({58,35;11,25;10,23},{45.35,47.65;17.56,18.44;16.09,16.91})', 'CONVERT(1,"gal","l")', 'CONVERT(1,"hr","mn")', 'CONVERT(1,"in","cm")',
  'CONVERT(1,"lbm","kg")', 'CONVERT(1,"mi","km")', 'CONVERT(100,"C","K")', 'CONVERT(2.5,"ft","sec")', 'CONVERT(68,"F","C")',
  'DATEDIF(43831,44255,"yd")', 'DATEDIF(43845,44215,"yd")', 'DATEDIF(44240,44600,"yd")', 'DATEVALUE("Mar 4, 2020")', 'DAYS360(43861,43890)',
  'DAYS360(43890,43921)', 'DAYS360(44255,44286)', 'DB(100,10,5,0.5)', 'DDB(2400,300,10,0.5)', 'F.TEST(Data!A1:A10,Data!B1:B10)',
  'FTEST(Data!A1:A10,Data!B1:B10)', 'FVSCHEDULE(1,"0.1")', 'GAUSS(1E-5)', 'GCD(Data!B11)', 'HYPGEOM.DIST(1,4,8,20,FALSE)',
  'HYPGEOM.DIST(1,4,8,20,TRUE)', 'HYPGEOMDIST(1,4,8,20)', 'INDEX(5,1)', 'ISOWEEKNUM(0)', 'ISOWEEKNUM(1)', 'ISOWEEKNUM(Data!C4)', 'ISOWEEKNUM(TRUE)',
  'ISPMT(-1,1,5,100)', 'LOOKUP(5,Data!A1:A10,Data!K1:N1)', 'MATCH(3,Data!F1:F10,1)', 'MATCH(5,5,0)', 'MATCH(5,Data!A1:A10*1,0)', 'MODE("x",1)',
  'MODE(1,2,"3",TRUE)', 'MODE(3,)', 'MODE(3,3,Data!C2)', 'MODE(Data!C4)', 'MODE(Data!C4,3)', 'MODE.SNGL("x",1)', 'MODE.SNGL(1,2,"3",TRUE)',
  'MODE.SNGL(3,)', 'MODE.SNGL(Data!C4)', 'MODE.SNGL(Data!C4,3)', 'MROUND(6.05,0.1)', 'MULTINOMIAL(100,70)', 'MULTINOMIAL(170)',
  'NEGBINOM.DIST(10,5,0.25,FALSE)', 'NEGBINOM.DIST(10,5,0.25,TRUE)', 'NEGBINOMDIST(10,5,0.25)', 'NUMBERVALUE("2020-02-29")',
  'PERCENTRANK(Data!A1:A10*1,0.5)', 'PERCENTRANK(Data!H1:H7,7,20)', 'PMT(-1,5,100)', 'PROB({0,1,2,3},{0.2,0.3,0.1,0.4},1,3)',
  'PROB({0,1,2,3},{0.2,0.3,0.1,0.4},2)', 'RATE(10,-100,1000)', 'ROMAN(49,1)', 'ROUND(1.5,-1E10)', 'ROUND(1.5,1E10)', 'SERIESSUM(2,0,2,{1,2,3})',
  'SUM(INDEX(Data!A1:A10,N(IF(1,{1,2,3}))))', 'SUM(INDEX(Data!A1:A10,{1,2,3}))', 'SUM(N(OFFSET(Data!A1,{0,1,2},0)))', 'SUM(OFFSET(Data!A1,{0,1,2},0))',
  'SUM(VLOOKUP(Data!A1:A3,Data!A1:B10,2,0))', 'SUMPRODUCT(Data!A11,2)', 'SUMPRODUCT(INDEX(Data!A1:A10,{1,2,3}))', 'T.TEST(Data!A1:A10,Data!B1:B10,1,2)',
  'T.TEST(Data!A1:A10,Data!B1:B10,2,1)', 'T.TEST(Data!A1:A10,Data!B1:B10,2,3)', 'TEXT(-2.5,"")', 'TEXT(43831,"e")', 'TEXT(43831,"g")', 'TEXT(5,"0 kg")',
  'TEXT(5,"0*")', 'TEXT(5,"0;0;0;0;0")', 'TEXT(5,"0_")', 'TEXT(5,"0x")', 'TEXT(5,"1")', 'TEXT(5,"a")', 'TEXT(5,"b0")', 'TEXT(5,"e")', 'TEXT(5,"n")',
  'TEXT(5,"x0")', 'TINV(1.005,1)', 'TTEST(Data!A1:A10,Data!B1:B10,1,2)', 'TTEST(Data!A1:A10,Data!B1:B10,2,1)', 'TTEST(Data!A1:A10,Data!B1:B10,2,3)',
  'VALUE("-(5)")', 'VALUE("12:60")', 'VALUE("5-")', 'VLOOKUP(5,Data!C1:D10,2)', 'WEEKNUM(0)', 'WEEKNUM(Data!C4)', 'XNPV(0.1,5,43831)', 'Z.TEST(Data!B1:B10,4)',
  'ZTEST(Data!B1:B10,4,2)',
];
/** Excel's Windows region (India) groups 12,34,567; FileStudio writes en-US text. */
const REGION = new Map([['FIXED(1234567.891,1)', '1,234,567.9']]);
/** Excel's own search for a rate stops at about 8 digits, some of its distributions at 12; a skew can be 0 but for rounding noise. */
const digitsOf = (f) => (/^X?IRR|^RATE/.test(f) ? 8 : /DIST|^EFFECT/.test(f) ? 12 : 13);
const noise = (f, a, b) => /^SKEW/.test(f) && Math.abs(a - b) < 1e-15;

test('formulas give the value of real Excel, or no value', async () => {
  const book = new Book(Object.fromEntries(FIXTURE.sheets.map((s) => [s.name, Object.fromEntries(s.cells.map(([a, t, v]) => [a, t === 'f' ? `=${v}` : v]))])), {
    names: Object.fromEntries(FIXTURE.names.map(([n, text, sheet]) => [sheet ? `${sheet}!${n}` : n, text])),
  });
  let row = 200;
  const cases = Object.entries(FIXTURE.cases).flatMap(([group, list]) => list.map(([f, want, ...rest]) => {
    const array = rest[rest.length - 1] === 'a';
    const cell = rest.length > (array ? 1 : 0) ? rest[0] : `H${row++ + 10000}`;
    return { group, f, want: show(val(want)) ?? 0, cell, flags: array ? S.CalcFlag.ArrayCSE : 0 };
  }));
  const got = await book.edit(Object.fromEntries(cases.map((x) => [`F!${x.cell}`, { f: x.f, flags: x.flags }])));
  const wrong = [];
  const missing = [];
  for (const x of cases) {
    const v = got[`F!${x.cell}`];
    if (typeof v === 'string' && v.startsWith('unsupported')) missing.push(x.f);
    else if (!same(v, REGION.get(x.f) ?? x.want, digitsOf(x.f)) && !noise(x.f, v, x.want)) wrong.push(`${x.group}: ${x.f} (${x.cell}) = ${v}, Excel ${x.want}`);
  }
  assert.deepEqual({ wrong, missing: missing.sort() }, { wrong: [], missing: NOT_CALCULATED.slice().sort() });
});

// Functions the recording Excel (2016) does not have: values from Microsoft's documentation of each function.
test('newer functions follow their documentation', async () => {
  await check([
    ['IFS(1>2,"a",2>1,"b")', 'b'],
    ['IFS(1>2,"a")', '#N/A'],
    ['SWITCH(2,1,"a",2,"b","c")', 'b'],
    ['SWITCH(9,1,"a",2,"b","c")', 'c'],
    ['SWITCH(9,1,"a")', '#N/A'],
    ['CONCAT(D!A1:B2,"!")', '1x2y!'],
    ['TEXTJOIN(", ",TRUE,D!B1:B4)', 'x, y, z'],
    ['TEXTJOIN(", ",FALSE,D!B1:B4)', 'x, y, , z'],
    ['MAXIFS(D!A1:A4,D!A1:A4,"<4")', 2],
    ['MINIFS(D!A1:A4,D!A1:A4,">1")', 2],
    ['MAXIFS(D!A1:A4,D!A1:A4,">100")', 0],
    ['_xlfn.XLOOKUP("y",D!B1:B4,D!A1:A4)', 2],
    ['XLOOKUP("q",D!B1:B4,D!A1:A4)', '#N/A'],
    ['XLOOKUP("q",D!B1:B4,D!A1:A4,"none")', 'none'],
    ['XLOOKUP(5,D!A1:A4,D!B1:B4,,-1)', 'y'],
    ['XLOOKUP(3,D!A1:A4,D!A1:A4,,1)', 7],
    ['SUM(XLOOKUP("y",D!B1:B4,D!A1:B4))', 2],
    ['XMATCH("z",D!B1:B4)', 4],
    ['XMATCH("?",D!B1:B4,2,-1)', 4],
    ['_xlfn.LET(_xlpm.x,5,_xlpm.y,_xlpm.x+1,_xlpm.x*_xlpm.y)', 30],
    ['SUM(_xlfn.SINGLE(D!A1:A1))', 1],
  ], { D: { A1: 1, A2: 2, A3: 7, A4: 9, B1: 'x', B2: 'y', B4: 'z' } });
});

test('every function has at least one tested formula', () => {
  const text = `${JSON.stringify(FIXTURE.cases)}${fs.readFileSync(__filename, 'utf8')}`;
  assert.deepEqual([...S.CALC_FUNCTIONS].filter((n) => !text.includes(`${n}(`)), []);
});

test('SUBTOTAL and AGGREGATE leave out filtered rows, and hidden rows when asked', async () => {
  await check(
    [['SUBTOTAL(9,D!A1:A4)', 13], ['SUBTOTAL(109,D!A1:A4)', 9], ['AGGREGATE(9,4,D!A1:A4)', 13], ['AGGREGATE(9,5,D!A1:A4)', 9], ['SUM(D!A1:A4)', 15]],
    { D: { A1: 1, A2: 2, A3: 4, A4: 8 } },
    { hidden: { 'D!2': 'filtered', 'D!3': 'hidden' } },
  );
});

test('unknown functions, tables, other workbooks and nested results are not guessed', async () => {
  const got = await calc(['FOO(1)', 'IF(TRUE,1,FOO(1))', '1+FOO(1)', 'IFERROR(FOO(1),5)', 'CUBEVALUE("a")', 'Table1[A]', '[1]S!A1+1', 'A1#', 'SUM((1,2)', 'DATEVALUE("3/4/2020")', '"3/4/2020"+1']);
  assert.deepEqual(got, [
    'unsupported:#NAME?', 1, 'unsupported:#NAME?', 'unsupported:#NAME?', 'unsupported:#NAME?', 'stale', 'stale', 'stale', 'stale', 'unsupported:#NAME?', 'unsupported:#NAME?',
  ]);
});

test('YEARFRAC over actual days: 1900 has 365 days in the average year (values of real Excel)', async () => {
  await check([
    ['YEARFRAC(61,43831,1)', 119.83640683335219], ['YEARFRAC(366,43831,1)', 119.00135761964023], ['YEARFRAC(366,732,1)', 1.0027397260273974], ['YEARFRAC(61,426,1)', 1], ['YEARFRAC(61,427,1)', 1.0027397260273974],
    ['YEARFRAC(200,1462,1)', 3.4556407447973716], ['YEARFRAC(200,2000,1)', 4.92925604746691], ['YEARFRAC(70,1156,1)', 2.9753424657534246], ['YEARFRAC(100,366,1)', 0.7287671232876712], ['YEARFRAC(367,43831,1)', 118.99794661190965],
  ]);
});

test('huge numbers in a formula do not stop the extension host', async () => {
  const list = ['DB(1E9,1,1E12,1E12)', 'DDB(1E9,1,1E12,1E12)', 'CUMIPMT(1E-10,1E12,1,1,1E12,0)', 'CUMPRINC(1E-10,1E12,1,1,1E12,0)', 'MULTINOMIAL(1E12,1E12)', 'COMBINA(1E9,1E9)', 'COMBIN(2E9,1E6)'];
  for (const f of list) {
    const start = performance.now();
    const [got] = await calc([f]);
    assert.ok(performance.now() - start < 1000, `${f} took ${Math.round(performance.now() - start)} ms`);
    assert.ok(typeof got !== 'number', `${f}: ${got}`);
  }
  await check([['MULTINOMIAL(100,71)', '#NUM!'], ['MULTINOMIAL(2,3,4)', 1260], ['DB(1000000,100000,6,1,7)', 186083 + 1 / 3], ['DDB(2400,300,3650,1)', 2400 * 2 / 3650]]);
});

test('the 1904 date system', async () => {
  await check([['DATE(1904,1,1)', 0], ['DATE(2020,3,1)', 42429], ['YEAR(0)', 1904], ['DAY(1)', 2], ['WEEKDAY(0)', 6], ['TEXT(42429,"yyyy-mm-dd")', '2020-03-01'], ['EDATE(42429,1)', 42460], ['DATEVALUE("2020-03-01")', 42429]], {}, { date1904: true });
});

test('NOW and TODAY use the local clock; results do not depend on the time zone', async () => {
  const now = () => new Date(2020, 1, 29, 18, 0, 0);
  await check([['NOW()', 43890.75], ['TODAY()', 43890]], {}, { now });
  if (process.env.CALC_ZONE) return;
  const { NODE_TEST_CONTEXT, ...env } = process.env; // with it the inner run does nothing
  for (const TZ of ['UTC', 'Asia/Kolkata', 'America/New_York', 'Pacific/Auckland']) {
    execFileSync(process.execPath, ['--test', '--test-name-pattern=real Excel|1904|NOW and TODAY', __filename], { env: { ...env, TZ, CALC_ZONE: '1' }, stdio: 'pipe' });
  }
});

// ----- dependency graph -----

const near = (book, addr) => [...book.graph.dependents(...Object.values(S.calcKeyCell(book.key(addr))))].map((n) => book.addr(n.key)).sort();
function graphOf(sheets, o) {
  const book = new Book(sheets, o);
  book.graph = new S.DependencyGraph(book);
  book.graph.build();
  return book;
}

test('graph: cells, ranges, whole columns and rows, 3D, names, other sheets', () => {
  const book = graphOf(
    { A: { B1: '=A1', B2: '=SUM(A1:A3)', B3: '=SUM(A:A)', B4: '=SUM(1:1)', B5: '=SUM(A:C!Z9)', B6: '=Rate*2', B7: "=B!A1+'A'!$A$2", B8: '=Both', C9: '=SUM(A1:A3)' }, B: { A1: 1 }, C: { A1: 1 } },
    { names: { Rate: 'A!$A$3', Both: 'Rate+C!$A$1' } },
  );
  assert.deepEqual(near(book, 'A!A1'), ['B1', 'B2', 'B3', 'B4', 'C9']);
  assert.deepEqual(near(book, 'A!A2'), ['B2', 'B3', 'B7', 'C9']);
  assert.deepEqual(near(book, 'A!A3'), ['B2', 'B3', 'B6', 'B8', 'C9']);
  assert.deepEqual(near(book, 'A!A1000000'), ['B3']);
  assert.deepEqual(near(book, 'B!A1'), ['B7']);
  assert.deepEqual(near(book, 'C!A1'), ['B8']);
  assert.deepEqual(near(book, 'B!Z9'), ['B5']);
  assert.deepEqual(near(book, 'C!A2'), []);
});

test('graph: plan is in calculation order and finds circles', () => {
  const book = graphOf({ A: { E1: '=D1+B1', D1: '=SUM(B1:C1)', C1: '=B1*2', B1: '=A1', G1: '=H1', H1: '=G1+A1', I1: '=H1', Z1: '=Y1' } });
  const plan = book.graph.plan([book.key('A1')]);
  assert.deepEqual(plan.order.map((n) => book.addr(n.key)), ['B1', 'C1', 'D1', 'E1', 'I1']);
  assert.deepEqual(plan.cyclic.map((n) => book.addr(n.key)).sort(), ['G1', 'H1']);
});

/** Repeatable random numbers. */
function randomOf(seed) {
  return (n) => {
    seed = (seed * 1103515245 + 12345) % 2147483648;
    return Math.floor((seed / 2147483648) * n);
  };
}

test('graph: updated after edits = built new; plans agree with a plain search', () => {
  const rnd = randomOf(7);
  const cell = () => `${'ABCDEF'[rnd(6)]}${1 + rnd(30)}`;
  const formula = () => (rnd(2) ? `=${cell()}+${cell()}` : `=SUM(${'ABC'[rnd(3)]}${1 + rnd(15)}:${'DEF'[rnd(3)]}${15 + rnd(15)})`).replace(/[A-F](?=\d)/g, (ch) => (rnd(4) ? ch : `$${ch}`));
  const cells = {};
  for (let i = 0; i < 60; i++) cells[cell()] = formula();
  const book = graphOf({ A: cells });
  for (let round = 0; round < 30; round++) {
    const removed = [];
    const added = [];
    for (let k = 0; k < 4; k++) {
      const a = cell();
      const key = book.key(a);
      if (book.formulas.has(key)) removed.push(key);
      book.put(a, rnd(3) ? formula() : 1);
      const i = added.findIndex((x) => S.calcKey(0, x.r, x.c) === key);
      if (i >= 0) added.splice(i, 1);
      if (book.formulas.has(key)) added.push(book.cellOf(key));
    }
    book.graph.update(removed, added);
    const other = new S.DependencyGraph(book);
    other.build();
    for (let k = 0; k < 10; k++) {
      const start = cell();
      const list = (g) => [...g.dependents(0, at(start).r, at(start).c)].map((n) => n.key).sort();
      assert.deepEqual(list(book.graph), list(other), start);
      const plan = book.graph.plan([book.key(start)]);
      const reached = new Set(book.formulas.has(book.key(start)) ? [book.key(start)] : []);
      const todo = [book.key(start)];
      while (todo.length) {
        const { r, c } = S.calcKeyCell(todo.pop());
        for (const n of other.dependents(0, r, c)) {
          if (reached.has(n.key)) continue;
          reached.add(n.key);
          todo.push(n.key);
        }
      }
      const all = [...plan.order, ...plan.cyclic].map((n) => n.key);
      assert.equal(new Set(all).size, all.length);
      assert.deepEqual(all.slice().sort(), [...reached].sort(), `closure of ${start}`);
      // Every formula comes after the planned formulas it reads (circles aside).
      const pos = new Map(plan.order.map((n, i) => [n.key, i]));
      for (const n of plan.order) {
        for (const d of other.dependents(0, n.r, n.c)) if (pos.has(d.key)) assert.ok(pos.get(d.key) > pos.get(n.key), 'order');
      }
    }
  }
});

// ----- engine -----

test('an edit recalculates its dependents only, over sheets and names', async () => {
  const book = new Book(
    { A: { A1: 1, A2: 2, B1: { f: 'SUM(A1:A2)', v: 3 }, B2: { f: 'B1*Rate', v: 6 }, C1: { f: 'A9', v: 99 }, D1: { f: 'IF(B1>5,"big","small")', v: 'small' } }, B: { A1: { f: "A!B2&\"x\"", v: '6x' }, B1: 2 } },
    { names: { Rate: 'B!$B$1' } },
  );
  assert.deepEqual(await book.edit({ A1: 2 }), { B1: 4, B2: 8, 'B!A1': '8x' }, 'C1 (a wrong stored value) and D1 (same result) are not reported');
  assert.deepEqual(await book.edit({ 'B!B1': 3 }), { B2: 12, 'B!A1': '12x' });
  assert.deepEqual(await book.edit({ A2: '=A1*10' }), { A2: 20, B1: 22, B2: 66, D1: 'big', 'B!A1': '66x' });
  assert.deepEqual(await book.edit({ A1: 3 }), { A2: 30, B1: 33, B2: 99, 'B!A1': '99x' });
  assert.deepEqual(await book.edit({ A2: 0 }), { B1: 3, B2: 9, D1: 'small', 'B!A1': '9x' });
});

test('a formula in a deleted, then used range; invalidate builds the graph again', async () => {
  const book = new Book({ A: { A1: 1, B1: { f: 'SUM(A1:A9)', v: 1 } } });
  await book.edit({ B1: null });
  assert.deepEqual(await book.edit({ A1: 5 }), {});
  assert.deepEqual(await book.edit({ C1: '=SUM(A1:A9)' }), { C1: 5 });
  assert.deepEqual(await book.edit({ A3: 1 }), { C1: 6 });
  book.engine.invalidate();
  assert.deepEqual(await book.edit({ A3: 2 }), { C1: 7 });
});

test('NOW and RAND keep their value after an edit that does not concern them', async () => {
  const book = new Book({ A: { A1: 1, B1: '=RAND()', B2: '=NOW()', B3: '=RANDBETWEEN(1,1000000)+A2', B4: '=B1' } });
  await book.edit({ B1: '=RAND()', B2: '=NOW()', B3: '=RANDBETWEEN(1,1000000)+A2' });
  const before = [book.get('B1'), book.get('B2'), book.get('B3')];
  assert.ok(before[0] >= 0 && before[0] < 1 && book.get('B4') === before[0]);
  assert.deepEqual(await book.edit({ A1: 2 }), {});
  assert.deepEqual([book.get('B1'), book.get('B2'), book.get('B3')], before);
  assert.deepEqual(Object.keys(await book.edit({ A2: 2 })), ['B3']);
});

test('OFFSET, INDIRECT and A1:INDEX(...) follow the cells they point to', async () => {
  const book = new Book({ A: { A1: 1, A2: 2, A3: 3, B1: '=INDIRECT("A"&C1)', C1: 2, D1: '=OFFSET(A1,2,0)', E1: '=SUM(A1:INDEX(A1:A3,C1))', F1: '=B1+D1', G1: '=SUMIF(A1:A3,">0",H1)', H2: 5 } });
  await book.edit({ C1: 2 });
  assert.deepEqual(['B1', 'D1', 'E1', 'F1', 'G1'].map((a) => book.get(a)), [2, 3, 3, 5, 5]);
  assert.deepEqual(await book.edit({ A2: 7 }), { B1: 7, E1: 8, F1: 10 });
  assert.deepEqual(await book.edit({ A3: 4 }), { D1: 4, F1: 11 });
  assert.deepEqual(await book.edit({ C1: 3 }), { B1: 4, E1: 12, F1: 8 });
  assert.deepEqual(await book.edit({ H3: 1 }), { G1: 6 }, 'SUMIF adds as many cells as the first range has');
});

test('OFFSET that points to a formula calculated in the same run', async () => {
  const book = new Book({ A: { A1: 1, B1: '=OFFSET(C1,0,1)', D1: '=E1+1', E1: '=A1*2', F1: '=B1' } });
  assert.deepEqual(await book.edit({ A1: 5 }), { B1: 11, D1: 11, E1: 10, F1: 11 });
  const ring = new Book({ A: { A1: 1, B1: '=INDIRECT("C1")', C1: '=B1+A1', D1: '=C1' } });
  assert.deepEqual(await ring.edit({ A1: 5 }), { B1: 'circular', C1: 'circular', D1: 'stale' });
});

test('an unsupported function marks everything that reads it', async () => {
  const book = new Book({ A: { A1: 1, B1: { f: 'FOO(A1)', v: 10 }, B2: { f: 'B1+1', v: 11 }, B3: { f: 'IFERROR(B1,0)', v: 10 }, B4: { f: 'A1+1', v: 2 }, B5: { f: 'COUNT(B1:B2)', v: 2 } } });
  assert.deepEqual(await book.edit({ A1: 2 }), { B1: 'unsupported:#NAME?', B2: 'unsupported:#NAME?', B3: 'unsupported:0', B4: 3, B5: 'unsupported:0' });
  assert.deepEqual(await book.edit({ B1: 5 }), { B2: 6, B3: 5, B5: 2 }, 'supported again');
});

test('taint also comes through a shared lookup list', async () => {
  const cells = { A1: 1, A2: 2, A3: '=FOO(Z1)', B1: 'a', B2: 'b', B3: 'c' };
  for (let i = 1; i <= 6; i++) cells[`C${i}`] = `=MATCH(${(i % 2) + 1}+Z1*0,A$1:A$3,0)`;
  const book = new Book({ A: cells });
  const got = await book.edit({ Z1: 0 });
  for (let i = 3; i <= 6; i++) assert.match(String(got[`C${i}`]), /^unsupported:/);
});

test('arrays over several cells keep their value (stale), and so do their readers', async () => {
  const { Opaque, ArrayCSE, DynamicArray } = S.CalcFlag;
  const book = new Book({ A: { A1: 1, A2: 2, B1: { f: 'A1:A2*2', v: 2, flags: Opaque }, B2: { f: 'B1+1', v: 3 }, C1: { f: 'SUM(A1:A2*2)', v: 6, flags: ArrayCSE }, D1: { f: 'SUM(A1:A2*A1:A2)', v: 5, flags: DynamicArray }, E1: { f: 'A1:A2', v: 1, flags: DynamicArray }, F1: { f: 'SUMPRODUCT(A1:A2*2)', v: 6 } } });
  assert.deepEqual(await book.edit({ A1: 3 }), { B1: 'stale', B2: 'stale', C1: 10, D1: 13, E1: 'stale', F1: 10 });
});

test('circular references keep their value and are listed', async () => {
  const book = new Book({ A: { A1: 1, B1: { f: 'C1+A1', v: 1 }, C1: { f: 'B1', v: 1 }, D1: { f: 'C1*2', v: 2 }, E1: { f: 'SUM(E1:E3)', v: 0 }, F1: { f: 'A1', v: 1 } } });
  book.engine.update([], []);
  const key = book.key('A1');
  book.put('A1', 2);
  const out = await book.engine.recalc([key]);
  assert.deepEqual(out.circular.map((k) => book.addr(k)).sort(), ['B1', 'C1']);
  assert.deepEqual(out.results.map((x) => [book.addr(x.key), x.value, x.calc]).sort(), [['B1', undefined, 'circular'], ['C1', undefined, 'circular'], ['D1', undefined, 'stale'], ['F1', 2, undefined]]);
});

test('a file without stored values: precedents are calculated first', async () => {
  const cells = { A1: 1 };
  for (let i = 2; i <= 3000; i++) cells[`A${i}`] = `=A${i - 1}+1`;
  cells.B1 = '=A3000+C1';
  const book = new Book({ A: cells });
  const got = await book.edit({ C1: 1 });
  assert.equal(got.B1, 3001);
  assert.equal(got.A2999, 2999);
});

test('formula text is never changed and the source is only read', async () => {
  const book = new Book({ A: { A1: 1, B1: '=sum( A1 , 2 ) ' } });
  const text = [...book.formulas.values()].map((f) => f.text);
  const values = new Map(book.values);
  await book.engine.recalc([book.key('A1')]);
  assert.deepEqual([...book.formulas.values()].map((f) => f.text), text);
  assert.deepEqual(book.values, values);
});

test('100,000 rows and 10,000 formulas: quick, and the host is not blocked', async () => {
  const rows = 100_000;
  const book = new Book({ A: {} });
  book.used[0] = { rows, cols: 52 };
  book.value = (sheet, r, c) => {
    const key = S.calcKey(sheet, r, c);
    return book.values.has(key) ? book.values.get(key) : c < 50 ? r + c : null;
  };
  for (let i = 1; i <= 10_000; i++) book.put(`AY${i}`, { f: i % 100 ? `SUM(A${i}:AX${i})*2` : `SUM(A1:A${i})`, v: 0 });
  book.put('AZ1', { f: 'SUM(A:A)', v: 0 });
  const run = async (cells) => {
    let worst = 0;
    let last = performance.now();
    let on = true;
    const tick = () => {
      const now = performance.now();
      worst = Math.max(worst, now - last);
      last = now;
      if (on) setImmediate(tick);
    };
    tick();
    const from = performance.now();
    const got = await book.edit(cells);
    const ms = performance.now() - from;
    on = false;
    return { got, ms, worst };
  };
  const first = await run({ B7: 1 });
  assert.deepEqual(Object.keys(first.got), ['AY7']);
  const second = await run({ B7: 2 });
  assert.equal(second.got.AY7, (49 * 6 + (49 * 50) / 2 - 1 + 2) * 2);
  const many = await run(Object.fromEntries(Array.from({ length: 2000 }, (_, i) => [`B${i + 1}`, 0])));
  assert.ok(Object.keys(many.got).length >= 1980);
  console.log(`first ${first.ms.toFixed(0)} ms, one edit ${second.ms.toFixed(1)} ms, 2,000 cells ${many.ms.toFixed(0)} ms, longest step ${Math.max(first.worst, second.worst, many.worst).toFixed(0)} ms`);
  assert.ok(first.ms < 2000 && second.ms < 200 && many.ms < 1000, 'time');
  assert.ok(Math.max(first.worst, second.worst) < 200, 'blocked');
});

test('a running total over 20,000 rows is planned without looking at every pair', async () => {
  const cells = { A1: 1 };
  for (let i = 1; i <= 20_000; i++) cells[`B${i}`] = { f: `SUM(C$1:C${i})`, v: 0 };
  for (let i = 1; i <= 20_000; i++) cells[`C${i}`] = { f: 'A$1', v: 0 };
  const book = graphOf({ A: cells });
  const from = performance.now();
  assert.equal(book.graph.plan([book.key('A1')]).order.length, 40_000);
  assert.ok(performance.now() - from < 3000);
});
