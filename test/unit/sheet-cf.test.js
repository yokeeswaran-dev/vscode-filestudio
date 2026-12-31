// Conditional-format paint (CellData.cf) and list validations of the workbook model, against what real Excel shows
// (test/fixtures/cf-oracle). The first rule here: a cell is NEVER painted in a way Excel does not paint it. A rule
// that cannot be decided exactly is not painted, and the known cases are listed (NOT_DRAWN).
'use strict';
const test = require('node:test');
const assert = require('node:assert/strict');
const fs = require('node:fs');
const path = require('node:path');
const JSZip = require('jszip');
const S = require('../.out/sheet.js');

const DIR = path.join(__dirname, '..', 'fixtures', 'cf-oracle');
const load = async (file) => S.workbookToModel(await S.loadWorkbook(fs.readFileSync(path.join(DIR, file))));
const oracle = (file) => JSON.parse(fs.readFileSync(path.join(DIR, file), 'utf8')).cols;

/** [column][row] -> { cell, style } of a sheet as the grid shows it (row 0 = the first data row). */
function painted(model, name) {
  const meta = model.getMeta();
  const index = meta.sheets.findIndex((s) => s.name === name);
  const { rows } = model.getRows(index, 1, meta.sheets[index].rowCount);
  const styles = model.getMeta().styles;
  return (col, row) => {
    const cell = rows.find((x) => x.r === row + 1)?.cells.find((x) => x.c === col);
    const style = styles[cell?.cf?.s ?? cell?.s ?? 0];
    return { cell, style, fill: style.fill ?? '' };
  };
}

/** The same colour; the parts of a scale colour may differ by 1 of 255. */
const near = (a, b) => a === b || (a !== '' && b !== '' && [1, 3, 5].every((i) => Math.abs(parseInt(a.slice(i, i + 2), 16) - parseInt(b.slice(i, i + 2), 16)) <= 1));

/** Cells Excel paints and FileStudio does not ('column name': rows of the data), because the answer is not certain. */
const NOT_DRAWN = {
  // COUNTIF reads such a text as a pattern or an operator ("a*", "*", ">1"), or as a percent / date / number of the locale
  dup: 'all', uniq: 'all', uniqmix: [22, 26], 'date text': 'all', tilde: [0, 1, 2], op: [3], exp: 'all', money: 'all', long: [],
  // Excel sorts '-' and "'" with other weights, and other scripts are not compared here
  'gt a': [2, 7, 9, 14, 26, 27], 'gt a b': [2, 7, 9, 14, 26, 27], 'gt 10': [2, 7, 9, 14, 26, 27], 'gt z': [26, 27], 'gt ab': [2, 7, 9, 14, 26, 27], 'gt coop': [7, 9, 26, 27], 'lt é': [2, 7, 14],
  // a text rule with a reference is only in the Excel 2010 extension of the file
  'contains =$BA$7': 'all', 'notContains =$BA$7': 'all', 'begins =$BA$7': 'all', 'ends =$BA$7': 'all',
};

for (const file of ['rules', 'more']) {
  test(`${file}.xlsx: every fill is Excel's`, async () => {
    const model = await load(`${file}.xlsx`);
    const wrong = [];
    const missing = {};
    let same = 0;
    let at = {};
    for (const col of oracle(`${file}.json`)) {
      const c = (at[col.sheet] = (at[col.sheet] ?? -1) + 1);
      const show = (at[`${col.sheet}!`] ??= painted(model, col.sheet));
      col.fill.split(' ').forEach((want, r) => {
        const { fill } = show(c, r);
        if (near(fill, want)) same++;
        else if (fill === '') (missing[col.name] ??= []).push(r);
        else wrong.push([col.sheet, col.name, r, fill, want]);
      });
    }
    assert.deepEqual(wrong, []);
    for (const [name, rows] of Object.entries(missing)) {
      if (NOT_DRAWN[name] === 'all') continue;
      assert.deepEqual(rows, NOT_DRAWN[name], name);
    }
    assert.ok(same > (file === 'rules' ? 5000 : 550), String(same));
  });
}

test('icon sets: the icon of every cell is Excel\'s; the three sets of Excel 2010 are not drawn', async () => {
  const show = painted(await load('rules.xlsx'), 'icon');
  const cols = oracle('rules.json').filter((c) => c.sheet === 'icon');
  cols.forEach((col, c) => {
    if (['set18', 'set19', 'set20'].includes(col.name)) {
      for (let r = 0; r < col.icons.length; r++) assert.equal(show(c, r).cell?.cf, undefined);
      return;
    }
    const got = [...col.icons].map((_, r) => show(c, r).cell?.cf?.icon).map((i) => (i ? i.index + 1 : 0)).join('');
    // Excel's filter names the icon of a reversed set by its place in the set: 3 = the icon drawn for the lowest values
    assert.equal(got, col.icons, col.name);
  });
  const at = (name) => cols.findIndex((c) => c.name === name);
  assert.deepEqual(show(at('noval'), 0).cell.cf.icon, { set: '3TrafficLights1', index: 0, showValue: false });
  assert.deepEqual(show(at('set1'), 0).cell.cf.icon, { set: '3Arrows', index: 0, showValue: true });
});

test('priorities: fonts, borders, number formats and stop-if-true merge as in Excel', async () => {
  const show = painted(await load('rules.xlsx'), 'prio');
  const cols = oracle('rules.json').filter((c) => c.sheet === 'prio');
  cols.forEach((col, c) => {
    col.look.forEach(([color, ...flags], r) => {
      const f = show(c, r).style.font ?? {};
      // an empty cell under no rule: Excel reports its own font (bold was only set on cells with a value)
      assert.deepEqual([f.color ?? '#000000', !!f.bold, !!f.italic, !!f.strike, !!f.underline], [color, ...flags.map(Boolean)], `${col.name} row ${r}`);
    });
  });
  const at = (name) => cols.findIndex((c) => c.name === name);
  const nf = at('numfmt');
  cols[nf].text.forEach((w, r) => {
    const { cell } = show(nf, r);
    assert.equal(cell?.cf?.text?.w ?? cell?.w ?? '', w, `numfmt row ${r}`);
  });
  assert.equal(show(nf, 6).cell.w, '60', 'the value of the cell (copy, find) is unchanged');
  const b = at('borders');
  assert.equal(show(b, 6).style.border.bottom.color, '#FF0000');
  assert.equal(show(b, 3).style.border.bottom.color, '#00FF00');
});

test('formulas.xlsx: rules with a formula are painted as in Excel (results, functions, arrays, names, other sheets, thresholds, averages)', async (t) => {
  // Not drawn on purpose: cells hidden by a filter count (SUBTOTAL), references made while it runs, functions that are not known,
  // a percentile that is a formula, ROW() as a threshold, and cells on the very edge of a standard deviation.
  const notDrawn = new Set(['row', 'SUBTOTAL(9,$A$2:$A2)>100', 'OFFSET($A2,1,0)>10', 'INDIRECT("A"&ROW())>10', 'CELL("row",$A2)=5', 'percent formula', 'percentile cell', 'icon percentile', 'q stdDev="1"', 'q stdDev="1" equalAverage="1"', '1 stdDev="1"', '1 stdDev="2"', '1 aboveAverage="0" stdDev="1"', '1 stdDev="1" equalAverage="1"']);
  const model = await load('formulas.xlsx');
  t.mock.method(performance, 'now', () => 0); // the colours are checked here: on a busy PC the time limit for slow rules must not end it
  const want = JSON.parse(fs.readFileSync(path.join(DIR, 'formulas.json'), 'utf8'));
  const colors = { '-': '', R: '#FF0000', G: '#00FF00', B: '#0000FF' };
  const { sheets } = model.getMeta();
  const wrong = [];
  const missing = new Set();
  let same = 0;
  for (const [name, cols] of Object.entries(want)) {
    const { rows } = model.getRows(sheets.findIndex((s) => s.name === name), 0, 30);
    const { styles } = model.getMeta();
    for (const [rule, c, line] of cols) {
      if (rule.startsWith('_xlfn.IFS')) continue; // the Excel that made the file does not have IFS
      line.split(' ').forEach((x, r) => {
        const cell = rows.find((row) => row.r === r)?.cells.find((y) => y.c === c);
        const got = name === 'icon' ? String(cell?.cf?.icon ? cell.cf.icon.index + 1 : 0) : styles[cell?.cf?.s ?? 0].fill ?? '';
        const expected = name === 'icon' ? x : colors[x] ?? x;
        if (got === expected || near(got, expected)) same++;
        else if (got === '' || got === '0') missing.add(rule);
        else wrong.push([name, rule, r, got, expected]);
      });
    }
  }
  assert.deepEqual(wrong, []);
  assert.deepEqual([...missing].filter((x) => !notDrawn.has(x)), []);
  assert.ok(same > 8500, String(same));
});

/** [x0, x1, colour, axis] of the bars of a column, rounded to 1 %. */
const bars = (show, c, n) =>
  Array.from({ length: n }, (_, r) => show(c, r).cell?.cf?.bar).map((b) => (b ? [Math.round(b.x0 * 100), Math.round(b.x1 * 100), b.color, ...(b.axis === undefined ? [] : [Math.round(b.axis * 100)])] : null));

test('data bars: length, axis and colours (Excel\'s picture of the same file)', async () => {
  const model = await load('more.xlsx');
  const show = painted(model, 'bar2');
  const names = oracle('more.json').filter((c) => c.sheet === 'bar2').map((c) => c.name);
  const B = '#638EC6';
  const N = '#FF0000';
  const of = (name, n) => bars(show, names.indexOf(name), n);
  assert.deepEqual(of('auto pos', 6), [[0, 10, B], [0, 20, B], [0, 30, B], [0, 50, B], [0, 75, B], [0, 100, B]]);
  // -50 .. 70: the axis at 50 / 120; no bar for 0; texts and blanks have none
  assert.deepEqual(of('auto neg', 10), [[0, 42, N, 42], [25, 42, N, 42], [41, 42, N, 42], [42, 42, B, 42], [42, 43, B, 42], [42, 50, B, 42], [42, 71, B, 42], [42, 100, B, 42], null, null]);
  assert.deepEqual(of('auto allneg', 4), [[50, 100, N], [70, 100, N], [90, 100, N], [0, 100, N]]);
  assert.deepEqual(of('num -100..100', 2), [[25, 50, N, 50], [40, 50, N, 50]]);
  assert.deepEqual(of('num 0..50 clamp', 8).map((x) => x.slice(0, 2)), [[0, 0], [0, 0], [0, 0], [0, 0], [0, 2], [0, 20], [0, 70], [0, 100]]);
  assert.deepEqual(of('mid', 2), [[14, 50, N, 50], [36, 50, N, 50]]);
  assert.deepEqual(of('none', 8).map((x) => x.slice(0, 3)), [[0, 0, N], [0, 25, N], [0, 41, N], [0, 42, B], [0, 43, B], [0, 50, B], [0, 71, B], [0, 100, B]]);
  assert.deepEqual(of('rtl neg', 1), [[58, 100, N, 58]]);
  assert.deepEqual(of('same neg', 1), [[0, 42, B, 42]]);
  assert.deepEqual(of('allneg minmax', 3).map((x) => x.slice(0, 2)), [[56, 100], [78, 100], [100, 100]]);
  assert.deepEqual(of('swap', 6).map((x) => x[1]), [0, 0, 17, 50, 92, 100]);
  assert.deepEqual(of('zeros', 1), [[50, 50, B, 50]]);
  const bar = (name) => show(names.indexOf(name), 0).cell.cf.bar;
  assert.equal(bar('noval neg').showValue, false);
  assert.equal(bar('auto neg').gradient, true);
  assert.equal(bar('auto neg solid').gradient, false);
  assert.equal(bar('border').border, '#000000');
  assert.equal(bar('auto neg').back, true, 'a negative bar starts at the axis on its right');
  assert.equal(bar('rtl neg').back, undefined);
});

test('data bars of Excel 2007 files run from 10 % to 90 %; equal values get half a bar', async () => {
  const model = await load('bars-2007.xlsx');
  const show = painted(model, 'b');
  const ends = (c, n) => bars(show, c, n).map((b) => b[1]);
  assert.deepEqual([ends(0, 2), ends(6, 2), ends(5, 3)], [[50, 50], [50, 50], [10, 43, 90]]);
  assert.deepEqual(ends(4, 6), [10, 19, 28, 46, 68, 90]);
  assert.deepEqual(ends(7, 6), [10, 10, 23, 50, 83, 90]);
});

/** A small workbook from raw sheet XML parts (dxf 0 = red fill, 1 = green fill, 2 = white font). */
async function book(cells, tail, { rows = {} } = {}) {
  const wb = new (require('exceljs').Workbook)();
  const ws = wb.addWorksheet('S');
  for (const [ref, v] of Object.entries(cells)) ws.getCell(ref).value = v;
  for (const [r, style] of Object.entries(rows)) Object.assign(ws.getRow(Number(r)), { fill: style, height: 20 });
  const zip = await JSZip.loadAsync(await wb.xlsx.writeBuffer());
  const part = 'xl/worksheets/sheet1.xml';
  zip.file(part, (await zip.file(part).async('string')).replace(/<pageMargins/, `${tail}<pageMargins`));
  const fill = (rgb) => `<dxf><fill><patternFill><bgColor rgb="${rgb}"/></patternFill></fill></dxf>`;
  const styles = (await zip.file('xl/styles.xml').async('string')).replace(/<dxfs[^>]*\/>|<dxfs.*?<\/dxfs>/, `<dxfs count="3">${fill('FFFF0000')}${fill('FF00FF00')}<dxf><font><color rgb="FFFFFFFF"/></font></dxf></dxfs>`);
  zip.file('xl/styles.xml', styles);
  return zip.generateAsync({ type: 'nodebuffer' });
}
const cf = (sqref, ...rules) => `<conditionalFormatting sqref="${sqref}">${rules.join('')}</conditionalFormatting>`;
const rule = (attrs, inner = '') => `<cfRule ${attrs}>${inner}</cfRule>`;
const is = (op, f, priority = 1, dxf = 0, more = '') => rule(`type="cellIs" dxfId="${dxf}" priority="${priority}" operator="${op}"${more}`, `<formula>${f}</formula>`);
const modelOf = async (...a) => S.workbookToModel(await S.loadWorkbook(await book(...a)));
const fillsOf = (m, start = 0, end = 20) => {
  const { rows } = m.getRows(0, start, end);
  const styles = m.getMeta().styles;
  const out = {};
  for (const row of rows) for (const c of row.cells) if (c.cf) out[`${String.fromCharCode(65 + c.c)}${row.r + 1}`] = styles[c.cf.s]?.fill;
  return out;
};
const RED = '#FF0000';
const GREEN = '#00FF00';

test('relative references count from the top-left cell of the whole sqref', async () => {
  const m = await modelOf({ A1: 1, B1: 5, A2: 9, B2: 5, D4: 1, E4: 2 }, cf('B1:B2 D4', is('greaterThan', 'A1')));
  assert.deepEqual(fillsOf(m), { B1: RED, D4: RED });
});

test('an operand that is not certain is not drawn, and hides only lower rules that set the same', async () => {
  for (const f of ['TODAY()', 'NOW()-1', 'RAND()', 'OFFSET(A1,0,1)', 'INDIRECT("A1")', 'NoSuch(1)', 'SUBTOTAL(9,A1:A2)', 'T[x]', '[1]S!$A$1', 'XLOOKUP(1,A1:A2,A1:A2)', 'A1+']) {
    const m = await modelOf({ A1: 9 }, cf('A1', is('lessThan', f, 1, 0), is('greaterThan', '5', 2, 1), is('greaterThan', '5', 3, 2)));
    const cell = m.getRows(0, 0, 1).rows[0].cells[0];
    const style = m.getMeta().styles[cell.cf.s];
    assert.equal(style.fill, undefined, f);
    assert.equal(style.font.color, '#FFFFFF', f);
  }
  const stop = await modelOf({ A1: 9 }, cf('A1', is('lessThan', 'A1+TODAY()', 1, 0, ' stopIfTrue="1"'), is('greaterThan', '5', 2, 2)));
  assert.deepEqual(fillsOf(stop), {});
  const known = await modelOf({ A1: 9, A2: 3 }, cf('A1:A2', is('lessThan', 'S!$A$1+A2-2'), is('greaterThan', 'SUM(A$1:A1)-1', 2, 1)));
  assert.deepEqual(fillsOf(known), { A1: RED, A2: RED });
});

const when = (f, priority = 1, dxf = 0, more = '') => rule(`type="expression" dxfId="${dxf}" priority="${priority}"${more}`, `<formula>${f}</formula>`);

test('formula rules: a cell without a known value, or a slow formula, is not drawn; the others are', async () => {
  const m = await modelOf({ A1: 1, A2: { formula: 'NoSuch()' }, A3: 3, B1: 1, B2: 1, B3: 1 }, cf('B1:B3', when('$A1&gt;0'), when('SUM($A$1:$A$3)&gt;0', 2, 1), when('IFERROR($A1,1)=1', 3, 2)));
  assert.deepEqual([fillsOf(m).B1, fillsOf(m).B2, fillsOf(m).B3], [RED, undefined, RED]);

  const cells = {};
  for (let r = 1; r <= 3000; r++) cells[`A${r}`] = r % 50;
  const slow = await modelOf(cells, cf('A1:A3000', when('SUMPRODUCT(($A$1:$A$3000=$A1)*($A$1:$A$3000&gt;=ROW($A$1:$A$3000)))&gt;=0'), when('$A1=7', 2, 1, '')));
  const start = performance.now();
  const both = fillsOf(slow, 0, 256);
  const ms = performance.now() - start;
  assert.ok(ms < 3000, `${ms} ms`);
  assert.equal(Object.values(both).includes(GREEN), false, 'the slow rule is the higher one: the lower fill is not certain');
  // a whole column: the formula runs for the rows asked for, not for a million
  const column = await modelOf({ A1: 7, A2: 8 }, cf('A:A', when('$A1=7')));
  assert.deepEqual([column.getMeta().sheets[0].cfRows, fillsOf(column, 0, 256)], [1048576, { A1: RED }]);
});

test('formula rules: the cells that change with an edit are named, also over ranges, names and other sheets', async () => {
  const zip = await JSZip.loadAsync(await book({ A1: 1, B1: 5, D20: 1 }, cf('A1:A9', when('$B2&gt;4')) + cf('C1:C5', when('COUNTIF($B$1:$B$30,$B1)&gt;1', 2)) + cf('E3:E6', when('SUM(B$1:B3)&gt;9', 3)) + cf('F1:F2', when('$A1=Goal', 4))));
  const wbPart = 'xl/workbook.xml';
  zip.file('xl/worksheets/sheet2.xml', '<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><sheetData><row r="3"><c r="A3"><v>1</v></c></row></sheetData></worksheet>');
  zip.file(wbPart, (await zip.file(wbPart).async('string')).replace('</sheets>', '<sheet name="Two" sheetId="2" r:id="rId77"/></sheets><definedNames><definedName name="Goal">Two!$A$3</definedName></definedNames>'));
  const rels = 'xl/_rels/workbook.xml.rels';
  zip.file(rels, (await zip.file(rels).async('string')).replace('</Relationships>', '<Relationship Id="rId77" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet2.xml"/></Relationships>'));
  const types = '[Content_Types].xml';
  zip.file(types, (await zip.file(types).async('string')).replace('</Types>', '<Override PartName="/xl/worksheets/sheet2.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/></Types>'));
  const m = S.workbookToModel(await S.loadWorkbook(await zip.generateAsync({ type: 'nodebuffer' })));
  const [one, two] = [m.sheetIdAt(0), m.sheetIdAt(1)];
  assert.equal(fillsOf(m).F1, RED);
  const after = (id, r) => m.conditionalRowsAfter(id, [r, r + 1]).map((x) => [x.sheetId === one ? 1 : 2, ...x.rows]);
  assert.deepEqual(after(one, 4), [[1, 0, 6]], 'B5: A4 by a relative row, C1:C5 by the fixed range, E3:E6 by the growing one, F by A5 = none');
  assert.deepEqual(after(one, 40), [[1, 2, 6]], 'below every fixed range: only the growing one is not certain');
  assert.deepEqual(after(two, 2), [[1, 0, 2]]);
  assert.deepEqual(after(two, 3), []);
  const plan = S.planEdit(m, { kind: 'setCells', sheetId: two, cells: [[2, 0, '8']] });
  S.applyEdit(m, plan);
  assert.equal(fillsOf(m).F1, undefined);
  S.invertEdit(m, plan);
  assert.equal(fillsOf(m).F1, RED);
});

test('a rule of the Excel 2010 extension (another sheet) hides the lower rules on its cells', async () => {
  const ext = '<extLst><ext uri="{78C0D931-6437-407d-A8EE-F0AAD7539E65}" xmlns:x14="http://schemas.microsoft.com/office/spreadsheetml/2009/9/main"><x14:conditionalFormattings><x14:conditionalFormatting xmlns:xm="http://schemas.microsoft.com/office/excel/2006/main"><x14:cfRule type="cellIs" priority="1" operator="greaterThan" id="{11111111-1111-1111-1111-111111111111}"><xm:f>Other!$A$1</xm:f></x14:cfRule><xm:sqref>A1</xm:sqref></x14:conditionalFormatting></x14:conditionalFormattings></ext></extLst>';
  const zip = await JSZip.loadAsync(await book({ A1: 9, A2: 9 }, cf('A1:A2', is('greaterThan', '5', 2))));
  const part = 'xl/worksheets/sheet1.xml';
  zip.file(part, (await zip.file(part).async('string')).replace('</worksheet>', `${ext}</worksheet>`));
  const m = S.workbookToModel(await S.loadWorkbook(await zip.generateAsync({ type: 'nodebuffer' })));
  assert.deepEqual(fillsOf(m), { A2: RED });
});

test('empty cells of the used range are painted; the format of their row stays under it', async () => {
  const m = await modelOf({ A1: 1, C3: 9 }, cf('A1:C3', rule('type="containsBlanks" dxfId="2" priority="1"', '<formula>LEN(TRIM(A1))=0</formula>')), { rows: { 2: { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FF123456' } } } });
  const { rows } = m.getRows(0, 0, 3);
  assert.deepEqual(rows.map((r) => r.cells.filter((c) => c.cf).map((c) => c.c)), [[1, 2], [0, 1, 2], [0, 1]]);
  const styles = m.getMeta().styles;
  assert.deepEqual([styles[rows[1].cells[0].cf.s].fill, styles[rows[1].cells[0].cf.s].font.color], ['#123456', '#FFFFFF']);
  // rows read for a copy (a column window) carry no paint
  assert.ok(m.getRows(0, 0, 3, 0, 2).rows.every((r) => r.cells.every((c) => !c.cf)));
});

const edit = (m, cells) => {
  const plan = S.planEdit(m, { kind: 'setCells', sheetId: m.sheetIdAt(0), cells });
  assert.ok(!plan.blocked && !plan.invalid, JSON.stringify(plan));
  return S.applyEdit(m, plan);
};

test('after an edit: statistics and operands are read again, and the model names the rows to paint again', async () => {
  const scale = rule('type="top10" dxfId="0" priority="1" rank="1"');
  const m = await modelOf({ A1: 1, A2: 2, A3: 3, C1: 5, B8: 4, B9: 6, B12: 1 }, cf('A1:A5', scale) + cf('B8:B9', is('greaterThan', '$C$1', 2)) + cf('B12', is('greaterThan', '0', 3)));
  assert.deepEqual(fillsOf(m), { A3: RED, B9: RED, B12: RED });
  const id = m.sheetIdAt(0);
  edit(m, [[0, 0, '9']]);
  assert.deepEqual(fillsOf(m), { A1: RED, B9: RED, B12: RED });
  assert.deepEqual(m.conditionalRowsAfter(id, [0, 1]), [[0, 5], [7, 9]].map((rows) => ({ sheetId: id, rows })));
  edit(m, [[0, 2, '3']]);
  assert.deepEqual(fillsOf(m), { A1: RED, B8: RED, B9: RED, B12: RED });
  assert.deepEqual(m.conditionalRowsAfter(id, [11, 12]), [], 'no rule reads row 12 for another row');
});

test('a new formula without a value is never guessed: rules over its range are not drawn', async () => {
  const m = await modelOf({ A1: 1, A2: 2 }, cf('A1:A3', rule('type="top10" dxfId="0" priority="1" rank="1"')) + cf('A1:A3', is('lessThan', '5', 2, 1)));
  edit(m, [[2, 0, '=A1+A2+50']]);
  const fills = fillsOf(m);
  assert.equal(fills.A3, undefined);
  assert.equal(fills.A2, undefined, 'the top value may be A3: the higher rule is not decided');
});

test('list validations: the text to type gives the value of the source cell back', async () => {
  const list = (sqref, f) => `<dataValidation type="list" allowBlank="1" showInputMessage="1" sqref="${sqref}"><formula1>${f}</formula1></dataValidation>`;
  const zip = await JSZip.loadAsync(await book({ A1: '007', A2: 1.23456, A3: 'apple', A4: '=x', A5: true, A6: 0.5 }, `<dataValidations count="4">${list('C1', '$A$1:$A$6')}${list('C2:C3', '"a,007,=b"')}${list('C4:C5', 'A1:A2')}${list('C6', 'A1:A2')}</dataValidations>`));
  const m = S.workbookToModel(await S.loadWorkbook(await zip.generateAsync({ type: 'nodebuffer' })));
  const lists = m.getMeta().sheets[0].validations;
  assert.deepEqual(lists[0].values, ['007', '1.23456', 'apple', '=x', 'TRUE', '0.5']);
  assert.deepEqual(lists[0].inputs, ["'007", '1.23456', 'apple', "'=x", 'TRUE', '0.5']);
  assert.deepEqual(lists[1].inputs ?? lists[1].values, ['a', '007', "'=b"], 'a literal item is typed; it never becomes a formula');
  assert.deepEqual(lists.map((l) => l.ranges.map((g) => [g.r0, g.r1])), [[[0, 0]], [[1, 2]], [[5, 5]]], 'a relative source over several cells differs per cell: no list');
  // the lists follow their source
  edit(m, [[2, 0, 'pear']]);
  const next = m.listsAfterEdit(m.sheetIdAt(0), [2, 3]);
  assert.deepEqual(next.map((s) => s.validations[0].values[2]), ['pear']);
  assert.deepEqual(m.listsAfterEdit(m.sheetIdAt(0), [2, 3]), [], 'nothing changed since');
  assert.deepEqual(m.listsAfterEdit(m.sheetIdAt(0), [9, 10]), []);
});

test('ranges.xlsx: ranges of one rule that overlap, and empty cells outside the used range, are painted as in Excel', async () => {
  const model = await load('ranges.xlsx');
  const want = JSON.parse(fs.readFileSync(path.join(DIR, 'ranges.json'), 'utf8'));
  model.getMeta().sheets.forEach((sheet, index) => {
    const { rows } = model.getRows(index, 0, 22);
    const { styles } = model.getMeta();
    const got = want[sheet.name].map((_, r) => Array.from({ length: 9 }, (_, c) => styles[rows.find((x) => x.r === r)?.cells.find((x) => x.c === c)?.cf?.s]?.fill ?? ''));
    const wrong = want[sheet.name].flatMap((line, r) => line.split(' ').flatMap((x, c) => (near(got[r][c], x === '-' ? '' : x) ? [] : [[sheet.name, r, c, got[r][c], x]])));
    assert.deepEqual(wrong, []);
  });
  const by = (name) => model.getMeta().sheets.find((s) => s.name === name);
  assert.deepEqual([by('blank').rowCount, by('blank').colCount, by('blank').cfRows], [3, 2, 20], 'the used range stays as it is');
  assert.deepEqual([by('cols').cfRows, by('dup').cfRows], [1048576, undefined]);
  // a rule on whole rows is painted in the columns the grid can show, not in all 16,384
  assert.ok(model.getRows(8, 11, 12).rows[0].cells.length <= 101);
});

test('rows outside the used range: only rules that an empty cell can match; they follow edits and moved rows', async () => {
  const m = await modelOf({ A1: 1, C1: 9 }, cf('A1:A40', is('greaterThan', '5')) + cf('B1:B30', is('lessThan', '$C$1', 2, 1)));
  const meta = () => m.getMeta().sheets[0];
  assert.deepEqual([meta().rowCount, meta().cfRows], [1, 30]);
  assert.equal(fillsOf(m, 25, 40).B30, GREEN);
  edit(m, [[0, 2, '-1']]);
  assert.deepEqual(fillsOf(m, 0, 40), {});
  assert.deepEqual(m.conditionalRowsAfter(m.sheetIdAt(0), [0, 1]), [{ sheetId: m.sheetIdAt(0), rows: [0, 30] }]);
  edit(m, [[34, 0, '7']]);
  assert.deepEqual([meta().rowCount, meta().cfRows, fillsOf(m, 0, 40)], [35, 30, { A35: RED }]);
});

test('numbers are compared by 15 digits; many rules on many cells stay cheap', async () => {
  const m = await modelOf({ A1: 0.1 + 0.2, A2: 1.00000000000001, A3: 1 - 1e-16, A4: 123456789012345.6, A5: -0.3 }, cf('A1', is('equal', '0.3')) + cf('A2:A3', is('equal', '1', 2)) + cf('A4', is('greaterThan', '123456789012345', 3)) + cf('A5', is('lessThan', '-0.30000000000000004', 4)));
  assert.deepEqual(fillsOf(m), { A1: RED, A3: RED, A4: RED });
  const cells = {};
  for (let r = 1; r <= 100; r++) for (let c = 0; c < 10; c++) cells[String.fromCharCode(65 + c) + r] = r * 7 + c;
  const many = await modelOf(cells, cf('A1:J100', ...Array.from({ length: 40 }, (_, i) => is('greaterThan', String(9000 + i), i + 1))));
  const real = Number.prototype.toPrecision;
  let calls = 0;
  Number.prototype.toPrecision = function (n) {
    calls++;
    return real.call(this, n);
  };
  try {
    many.getRows(0, 0, 100);
  } finally {
    Number.prototype.toPrecision = real;
  }
  assert.ok(calls < 5000, String(calls) + ' slow comparisons for 40,000');
});

test('a list keeps its items when only the format of its source cells changes', async () => {
  const lists = '<dataValidations count="1"><dataValidation type="list" sqref="C1"><formula1>$A$1:$A$4</formula1></dataValidation></dataValidations>';
  const m = await modelOf({ A1: 0.1, A2: 'b', A4: 0.3 }, lists);
  const id = m.sheetIdAt(0);
  const style = (delta) => {
    const plan = S.planEdit(m, { kind: 'style', sheetId: id, ranges: [{ r0: 0, c0: 0, r1: 3, c1: 0 }], delta });
    assert.ok(plan.after, JSON.stringify(plan));
    const change = S.applyEdit(m, plan);
    return m.listsAfterEdit(id, change.rows).map((s) => s.validations?.[0].values);
  };
  assert.deepEqual(style({ bold: true }), [], 'the same items');
  assert.deepEqual(m.getMeta().sheets[0].validations[0].values, ['0.1', 'b', '0.3']);
  assert.deepEqual(style({ numFmt: '0%' }), [['10%', 'b', '30%']]);
  edit(m, [[1, 0, '7']]);
  assert.deepEqual(m.listsAfterEdit(id, [1, 2]).map((s) => s.validations[0].values), [['10%', '7%', '30%']]);
});
