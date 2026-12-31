// Cut and paste in xlsx (0.2.5): the reference rule against what Excel 16 made of 797 references in 13 cuts (test/fixtures/cut-oracle.json).
// The whole edit (cells, undo, save) is in test/host/sheet-rules-edit.test.js.
const { test } = require('node:test');
const assert = require('node:assert/strict');
const S = require('../.out/sheet.js');
const oracle = require('../fixtures/cut-oracle.json');

const range = (text) => {
  const [a, b = a] = text.split(':').map((s) => /^([A-Z]+)(\d+)$/.exec(s));
  const col = (s) => [...s].reduce((n, x) => n * 26 + x.charCodeAt(0) - 64, 0) - 1;
  return { r0: a[2] - 1, c0: col(a[1]), r1: b[2] - 1, c1: col(b[1]) };
};

test('a cut changes every reference as Excel does, or is refused', () => {
  let refused = 0;
  for (const { src, dst, changed } of oracle.cases) {
    const from = range(src);
    const to = range(dst);
    const op = { kind: 'move', sheet: 'D', from, dr: to.r0 - from.r0, dc: to.c0 - from.c0 };
    oracle.refs.forEach((ref, i) => {
      if (ref === 'D!A1:XFD1') return; // Excel writes 1:1 for it, moved or not
      const excel = changed[i] ?? ref;
      const res = S.rewriteFormula(ref, op, { sheet: 'X', r: 0, c: 0 });
      if (res.block) {
        assert.ok(res.block === 'uneven' || (res.block === 'ref' && /#REF!/.test(excel)), `${src} > ${dst}: ${ref} is ${excel} in Excel, here ${res.block}`);
        if (res.block === 'uneven') refused++;
      } else assert.equal(res.text, excel, `${src} > ${dst}: ${ref}`);
    });
  }
  assert.ok(refused <= 229, `${refused} refused`);
});

test('a cut: references without the sheet, on other sheets, names', () => {
  const op = { kind: 'move', sheet: 'D', from: range('B2:B3'), dr: 3, dc: 2 };
  const cell = (text, sheet = 'D') => S.rewriteFormula(text, op, { sheet, r: 0, c: 0 }).text;
  assert.equal(cell('A1+$B$2*B3+T!B2+SUM(B2:B3)'), 'A1+$D$5*D6+T!B2+SUM(D5:D6)');
  assert.equal(cell('B2+D!B2', 'T'), 'B2+D!D5');
  assert.equal(cell('"B2"&[1]D!B2&Name&#REF!'), '"B2"&[1]D!B2&Name&#REF!');
  assert.equal(S.shiftName('D!$B$2,D!B2,D!$B2', op, null).text, 'D!$D$5,D!B2,D!$B2');
  assert.equal(S.shiftName('SUM(D!$B$2:$B$3)', op, null).text, 'SUM(D!$D$5:$D$6)');
  assert.equal(S.shiftName('B2', op, null).block, 'unreadable');
});
