// Excel's wildcards in Find / Replace (0.2.2 S4): xlsxFindPattern gives, for every pattern and text, what Excel's own
// Replace gave (helpers/xlsx-wildcards.json: recorded through Excel COM, Range.Replace(pattern, '_')).
'use strict';
const { test } = require('node:test');
const assert = require('node:assert/strict');
const { inTime, workOf } = require('../in-time');
const S = require('../.out/sheet.js');
const { subjects, cases } = require('./helpers/xlsx-wildcards.json');

const q = (text, more = {}) => ({ scope: 's1', text, matchCase: false, regex: false, wholeCell: false, lookIn: 'values', ...more });

test('wildcards replace the same parts as Excel', () => {
  assert.ok(cases.length > 60);
  for (const [text, wholeCell, out] of cases) {
    const found = S.xlsxFindPattern(q(text, { wholeCell }));
    if (text === '~') {
      assert.match(found.invalid, /~~/); // nothing is left to search
      continue;
    }
    subjects.forEach((s, i) => assert.equal(s.replace(found.re, () => '_'), out[i], `${text}${wholeCell ? ' (whole cell)' : ''} on ${s}`));
  }
});

test('many wildcards stay fast; a regular expression and a text without wildcards are not touched', async () => {
  const many = S.xlsxFindPattern(q('a*'.repeat(400) + 'b'));
  await inTime(() => workOf(() => many.re.test('a'.repeat(Math.min(many.maxCell, 32767)))), 200, 'many wildcards');
  const whole = S.xlsxFindPattern(q('a*'.repeat(400) + 'b', { wholeCell: true }));
  await inTime(() => workOf(() => {
    assert.equal(whole.re.test('a'.repeat(32766) + 'b'), true);
    assert.equal(whole.re.test('a'.repeat(32767)), false);
  }), 200, 'the whole cell');
  assert.equal(S.xlsxFindPattern(q('a*c', { regex: true })).re.source, 'a*c');
  assert.equal(S.xlsxFindPattern(q('a.c')).re.source, 'a\\.c');
  assert.equal(S.csvFindPattern(q('a*c')).re.source, 'a\\*c', 'delimited text: the characters themselves, as before');
});
