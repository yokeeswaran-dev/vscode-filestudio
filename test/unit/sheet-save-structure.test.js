// S3a of SPEC-0.2.2 (src/renderers/sheet.ts XLSX PATCH sub-sections merges, row and column props, sheet ops, and XLSX SAVE
// verify): merge / unmerge, rowProps / colProps, tabColor, sheetState, sheetAdd, sheetMove are written into the file XML,
// every byte outside the changed elements stays the same, and V1-V3 learn each op's changed parts.
// The ops are made by hand here (S2 builds the planners in parallel). Run with `npm test`.
const { test } = require('node:test');
const assert = require('node:assert/strict');
const fs = require('node:fs');
const path = require('node:path');
const JSZip = require('jszip');

const S = require('../.out/sheet.js');

const NS_MAIN = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main';
const NS_R = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
const REL = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
const CT = 'application/vnd.openxmlformats-officedocument.spreadsheetml';
const DECL = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n';

const STYLES =
  `${DECL}<styleSheet xmlns="${NS_MAIN}">` +
  '<fonts count="2"><font><sz val="11"/><name val="Calibri"/></font><font><b/><sz val="11"/><name val="Calibri"/></font></fonts>' +
  '<fills count="2"><fill><patternFill patternType="none"/></fill><fill><patternFill patternType="gray125"/></fill></fills>' +
  '<borders count="1"><border><left/><right/><top/><bottom/><diagonal/></border></borders>' +
  '<cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs>' +
  '<cellXfs count="2"><xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/>' +
  '<xf numFmtId="0" fontId="1" fillId="0" borderId="0" xfId="0" applyFont="1"/></cellXfs>' +
  '<cellStyles count="1"><cellStyle name="Normal" xfId="0" builtinId="0"/></cellStyles></styleSheet>';

/** A worksheet part: `rows` = inside of <sheetData>; `head` before it, `tail` after it. */
function sheetXml(rows, { head = '', tail = '' } = {}) {
  return `${DECL}<worksheet xmlns="${NS_MAIN}" xmlns:r="${NS_R}">${head}<sheetData>${rows}</sheetData>${tail}</worksheet>`;
}

/**
 * A small xlsx from raw parts. o: { sheets: [{ name, xml, sheetId?, state? }], names?: inside of <definedNames>,
 * view?: attributes of <workbookView>, app?: false = docProps/app.xml without titles }.
 */
async function makeXlsx(o) {
  const zip = new JSZip();
  const overrides = [`<Override PartName="/xl/workbook.xml" ContentType="${CT}.sheet.main+xml"/>`];
  const rels = [];
  o.sheets.forEach((sheet, i) => {
    zip.file(`xl/worksheets/sheet${i + 1}.xml`, sheet.xml);
    overrides.push(`<Override PartName="/xl/worksheets/sheet${i + 1}.xml" ContentType="${CT}.worksheet+xml"/>`);
    rels.push(`<Relationship Id="rId${i + 1}" Type="${REL}/worksheet" Target="worksheets/sheet${i + 1}.xml"/>`);
  });
  zip.file('xl/styles.xml', STYLES);
  overrides.push(`<Override PartName="/xl/styles.xml" ContentType="${CT}.styles+xml"/>`);
  rels.push(`<Relationship Id="rIdS" Type="${REL}/styles" Target="styles.xml"/>`);
  zip.file('xl/sharedStrings.xml', `${DECL}<sst xmlns="${NS_MAIN}" count="1" uniqueCount="1"><si><t>zero</t></si></sst>`);
  overrides.push(`<Override PartName="/xl/sharedStrings.xml" ContentType="${CT}.sharedStrings+xml"/>`);
  rels.push(`<Relationship Id="rIdT" Type="${REL}/sharedStrings" Target="sharedStrings.xml"/>`);
  overrides.push('<Override PartName="/docProps/app.xml" ContentType="application/vnd.openxmlformats-officedocument.extended-properties+xml"/>');
  zip.file('[Content_Types].xml', `${DECL}<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">` +
    '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>' +
    `<Default Extension="xml" ContentType="application/xml"/>${overrides.join('')}</Types>`);
  zip.file('_rels/.rels', `${DECL}<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">` +
    `<Relationship Id="rId1" Type="${REL}/officeDocument" Target="xl/workbook.xml"/>` +
    `<Relationship Id="rId2" Type="${REL}/extended-properties" Target="docProps/app.xml"/></Relationships>`);
  zip.file('xl/_rels/workbook.xml.rels', `${DECL}<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">${rels.join('')}</Relationships>`);
  zip.file('xl/workbook.xml', `${DECL}<workbook xmlns="${NS_MAIN}" xmlns:r="${NS_R}">` +
    `<bookViews><workbookView xWindow="0" yWindow="0" windowWidth="1000" windowHeight="800"${o.view ?? ''}/></bookViews><sheets>` +
    o.sheets.map((s, i) => `<sheet name="${s.name}" sheetId="${s.sheetId ?? i + 1}"${s.state ? ` state="${s.state}"` : ''} r:id="rId${i + 1}"/>`).join('') +
    `</sheets>${o.names ? `<definedNames>${o.names}</definedNames>` : ''}<calcPr calcId="191029"/></workbook>`);
  const n = o.sheets.length;
  const titles = o.app === false ? '' :
    `<HeadingPairs><vt:vector size="2" baseType="variant"><vt:variant><vt:lpstr>Worksheets</vt:lpstr></vt:variant><vt:variant><vt:i4>${n}</vt:i4></vt:variant></vt:vector></HeadingPairs>` +
    `<TitlesOfParts><vt:vector size="${n}" baseType="lpstr">${o.sheets.map((s) => `<vt:lpstr>${s.name}</vt:lpstr>`).join('')}</vt:vector></TitlesOfParts>`;
  zip.file('docProps/app.xml', `${DECL}<Properties xmlns="http://schemas.openxmlformats.org/officeDocument/2006/extended-properties" ` +
    `xmlns:vt="http://schemas.openxmlformats.org/officeDocument/2006/docPropsVTypes"><Application>Microsoft Excel</Application>${titles}</Properties>`);
  return zip.generateAsync({ type: 'nodebuffer', compression: 'DEFLATE' });
}

async function part(bytes, name) {
  const zip = S.parseZip(bytes);
  const entry = zip.get(name);
  return entry ? (await S.readEntry(zip, entry)).toString('utf8') : undefined;
}

/** Names of the entries whose raw bytes differ (or that were added '+' / removed '-'). */
function changedEntries(a, b) {
  const za = S.parseZip(a);
  const zb = S.parseZip(b);
  const out = [];
  for (const e of za.entries) {
    const n = zb.get(e.name);
    if (!n) out.push(`-${e.name}`);
    else if (!za.buf.subarray(e.dataStart, e.dataStart + e.csize).equals(zb.buf.subarray(n.dataStart, n.dataStart + n.csize))) out.push(e.name);
  }
  for (const e of zb.entries) if (!za.get(e.name)) out.push(`+${e.name}`);
  return out.sort();
}

/** The bytes with some parts replaced (text) — keeps every other entry byte-identical. */
async function tamper(bytes, parts) {
  return (await S.writeZip(S.parseZip(bytes), new Map(Object.entries(parts).map(([k, v]) => [k, [Buffer.from(v, 'utf8')]])))).bytes;
}

async function save(base, ops, expect = [], o) {
  const { bytes, report } = await S.buildXlsx(base, ops);
  await S.verifyXlsx(base, bytes, ops, expect, o ?? { deep: true });
  return { bytes, report };
}

async function meta(bytes) {
  const model = S.workbookToModel(await S.loadWorkbook(new Uint8Array(bytes)));
  return { model, meta: model.getMeta() };
}

const R = (r0, c0, r1, c1) => ({ r0, c0, r1, c1 });
const isPatchError = (re) => (err) => err instanceof S.PatchError && (!re || re.test(err.message));
const isVerify = (step, re) => (err) => err instanceof S.SaveVerifyError && err.step === step && (!re || re.test(err.message));

const ROWS3 = '<row r="1"><c r="A1" t="s"><v>0</v></c><c r="B1" s="1"><v>2</v></c><c r="C1"><v>3</v></c></row>' +
  '<row r="2"><c r="A2"><v>4</v></c><c r="B2"><f>A2*2</f><v>8</v></c></row>' +
  '<row r="3" spans="1:3"><c r="A3"><v>7</v></c></row>';

// ----- merges -----

test('merge: <mergeCells> is added after <sheetData> in schema order; non-anchor values are cleared (styles kept); other parts stay byte-identical', async () => {
  const tail = '<phoneticPr fontId="1"/><pageMargins left="0.7" right="0.7" top="0.75" bottom="0.75" header="0.3" footer="0.3"/>';
  const base = await makeXlsx({ sheets: [{ name: 'S1', xml: sheetXml(ROWS3, { tail }) }, { name: 'S2', xml: sheetXml('<row r="1"><c r="A1"><v>1</v></c></row>') }] });
  const { bytes } = await save(base, [{ kind: 'merge', sheet: 1, range: R(0, 0, 1, 1) }], [
    { sheet: 1, r: 0, c: 0, value: { t: 's', v: 'zero' } },
    { sheet: 1, r: 0, c: 1, value: null, styleIndex: 1 },
    { sheet: 1, r: 1, c: 0, value: null },
    { sheet: 1, r: 1, c: 1, value: null },
  ]);
  assert.deepEqual(changedEntries(base, bytes), ['xl/workbook.xml', 'xl/worksheets/sheet1.xml']);
  const xml = await part(bytes, 'xl/worksheets/sheet1.xml');
  assert.match(xml, /<\/sheetData><mergeCells count="1"><mergeCell ref="A1:B2"\/><\/mergeCells><phoneticPr fontId="1"\/>/);
  assert.match(xml, /<c r="B1" s="1"\/>/);
  assert.ok(xml.includes('<c r="C1"><v>3</v></c>'), 'a cell outside the range is kept');
  assert.ok(xml.includes('<row r="3" spans="1:3"><c r="A3"><v>7</v></c></row>'), 'rows outside the range are byte-identical');
  assert.ok(!xml.includes('A2*2'), 'the formula of a non-anchor cell is cleared');
  const { meta: m } = await meta(bytes);
  assert.deepEqual(m.sheets[0].merges, [R(0, 0, 1, 1)]);
});

test('merge: an existing <mergeCells> gets one more <mergeCell> and its count; unmerge removes it, the last one removes the element', async () => {
  const tail = '<mergeCells count="1"><mergeCell ref="D1:E1"/></mergeCells><pageMargins left="0.7" right="0.7" top="0.75" bottom="0.75" header="0.3" footer="0.3"/>';
  const base = await makeXlsx({ sheets: [{ name: 'S1', xml: sheetXml(ROWS3, { tail }) }] });
  const { bytes } = await save(base, [{ kind: 'merge', sheet: 1, range: R(4, 0, 4, 2) }]);
  assert.match(await part(bytes, 'xl/worksheets/sheet1.xml'), /<mergeCells count="2"><mergeCell ref="D1:E1"\/><mergeCell ref="A5:C5"\/><\/mergeCells>/);
  const { bytes: b2 } = await save(base, [{ kind: 'merge', sheet: 1, range: R(4, 0, 4, 2) }, { kind: 'unmerge', sheet: 1, range: R(0, 3, 0, 4) }]);
  assert.match(await part(b2, 'xl/worksheets/sheet1.xml'), /<mergeCells count="1"><mergeCell ref="A5:C5"\/><\/mergeCells>/);
  const { bytes: b3 } = await save(base, [{ kind: 'unmerge', sheet: 1, range: R(0, 3, 0, 4) }]);
  const x3 = await part(b3, 'xl/worksheets/sheet1.xml');
  assert.ok(!x3.includes('mergeCell'), x3);
  assert.ok(x3.includes('</sheetData><pageMargins'), 'the rest of the tail is kept');
  // A merge, then its unmerge in the same journal: no <mergeCells> is left behind.
  const plain = await makeXlsx({ sheets: [{ name: 'S1', xml: sheetXml(ROWS3) }] });
  const { bytes: b4 } = await save(plain, [{ kind: 'merge', sheet: 1, range: R(5, 0, 5, 1) }, { kind: 'unmerge', sheet: 1, range: R(5, 0, 5, 1) }]);
  assert.ok(!(await part(b4, 'xl/worksheets/sheet1.xml')).includes('mergeCell'));
});

test('merge: refused (PatchError) for one cell, a range off the sheet, an overlap with a merge, an array formula or a table; unmerge of an unknown range', async () => {
  const tail = '<mergeCells count="1"><mergeCell ref="D1:E2"/></mergeCells>';
  const rows = '<row r="1"><c r="A1"><v>1</v></c></row><row r="7"><c r="A7"><f t="array" ref="A7:B8">X1:Y2</f><v>1</v></c></row>';
  const base = await makeXlsx({ sheets: [{ name: 'S1', xml: sheetXml(rows, { tail }) }] });
  await assert.rejects(S.buildXlsx(base, [{ kind: 'merge', sheet: 1, range: R(0, 0, 0, 0) }]), isPatchError(/one cell/));
  await assert.rejects(S.buildXlsx(base, [{ kind: 'merge', sheet: 1, range: R(0, 0, 1048576, 1) }]), isPatchError());
  await assert.rejects(S.buildXlsx(base, [{ kind: 'merge', sheet: 1, range: R(1, 4, 2, 5) }]), isPatchError(/D1:E2/));
  await assert.rejects(S.buildXlsx(base, [{ kind: 'merge', sheet: 1, range: R(7, 1, 7, 3) }]), isPatchError(/array/));
  await assert.rejects(S.buildXlsx(base, [{ kind: 'unmerge', sheet: 1, range: R(0, 3, 0, 4) }]), isPatchError(/not merged/));
  const tableBase = await withTable(sheetXml(rows), 'A10:B12');
  await assert.rejects(S.buildXlsx(tableBase, [{ kind: 'merge', sheet: 1, range: R(10, 1, 10, 2) }]), isPatchError(/table/));
  await S.buildXlsx(tableBase, [{ kind: 'merge', sheet: 1, range: R(12, 0, 12, 1) }]);
});

/** sheet1 with a table part of this ref. */
async function withTable(sheet1, ref) {
  const base = await makeXlsx({ sheets: [{ name: 'S1', xml: sheet1.replace('</worksheet>', '<tableParts count="1"><tablePart r:id="rIdTb"/></tableParts></worksheet>') }] });
  const zip = await JSZip.loadAsync(base);
  zip.file('xl/worksheets/_rels/sheet1.xml.rels', `${DECL}<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">` +
    `<Relationship Id="rIdTb" Type="${REL}/table" Target="../tables/table1.xml"/></Relationships>`);
  zip.file('xl/tables/table1.xml', `${DECL}<table xmlns="${NS_MAIN}" id="1" name="T1" displayName="T1" ref="${ref}"><tableColumns count="2">` +
    '<tableColumn id="1" name="a"/><tableColumn id="2" name="b"/></tableColumns></table>');
  return zip.generateAsync({ type: 'nodebuffer', compression: 'DEFLATE' });
}

test('merge: a shared-formula master in a non-anchor cell is refused while its clones keep pointing at it (D-068)', async () => {
  const rows = '<row r="1"><c r="A1"><v>1</v></c><c r="B1"><f t="shared" ref="B1:B3" si="0">A1+1</f><v>2</v></c></row>' +
    '<row r="2"><c r="B2"><f t="shared" si="0"/><v>1</v></c></row><row r="3"><c r="B3"><f t="shared" si="0"/><v>1</v></c></row>';
  const base = await makeXlsx({ sheets: [{ name: 'S1', xml: sheetXml(rows) }] });
  await assert.rejects(S.buildXlsx(base, [{ kind: 'merge', sheet: 1, range: R(0, 0, 0, 1) }]), isPatchError(/shared formula/));
});

// ----- row and column props -----

test('rowProps: height on an existing row, a new self-closing row in order, reset to default; untouched rows stay byte-identical', async () => {
  const rows = '<row r="1" spans="1:3" ht="30" customHeight="1" x14ac:dyDescent="0.25"><c r="A1"><v>1</v></c></row><row r="3"><c r="A3"><v>3</v></c></row><row r="9"><c r="A9"><v>9</v></c></row>';
  const xml = sheetXml(rows).replace('<worksheet ', '<worksheet xmlns:x14ac="http://schemas.microsoft.com/office/spreadsheetml/2009/9/ac" ');
  const base = await makeXlsx({ sheets: [{ name: 'S1', xml }] });
  const { bytes } = await save(base, [{ kind: 'rowProps', sheet: 1, rows: [2, 4], height: 22.5 }, { kind: 'rowProps', sheet: 1, rows: [0], height: null }]);
  const out = await part(bytes, 'xl/worksheets/sheet1.xml');
  assert.ok(out.includes('<row r="1" spans="1:3" x14ac:dyDescent="0.25"><c r="A1"><v>1</v></c></row>'), out);
  assert.ok(out.includes('<row r="3" ht="22.5" customHeight="1"><c r="A3"><v>3</v></c></row>'), out);
  assert.ok(out.includes('</row><row r="5" ht="22.5" customHeight="1"/><row r="9">'), out);
  assert.deepEqual(changedEntries(base, bytes), ['xl/workbook.xml', 'xl/worksheets/sheet1.xml']);
  const { meta: m } = await meta(bytes);
  assert.equal(m.sheets[0].rows[0]?.h, undefined);
  assert.ok(m.sheets[0].rows[2].h > 0 && m.sheets[0].rows[4].h === m.sheets[0].rows[2].h);
  await assert.rejects(S.buildXlsx(base, [{ kind: 'rowProps', sheet: 1, rows: [0], height: -1 }]), isPatchError());
  await assert.rejects(S.buildXlsx(base, [{ kind: 'rowProps', sheet: 1, rows: [0], height: 410 }]), isPatchError());
  await assert.rejects(S.buildXlsx(base, [{ kind: 'rowProps', sheet: 1, rows: [1048576], height: 10 }]), isPatchError());
});

test('rowProps: a style delta derives an xf from the row style and sets s + customFormat; cells keep their own s', async () => {
  const rows = '<row r="1" s="1" customFormat="1"><c r="A1" s="1"><v>1</v></c></row><row r="2"><c r="A2"><v>2</v></c></row>';
  const base = await makeXlsx({ sheets: [{ name: 'S1', xml: sheetXml(rows) }] });
  const { bytes } = await save(base, [{ kind: 'rowProps', sheet: 1, rows: [0, 1], style: [{ italic: true }] }]);
  const out = await part(bytes, 'xl/worksheets/sheet1.xml');
  const s0 = /<row r="1" s="(\d+)" customFormat="1">/.exec(out)?.[1];
  const s1 = /<row r="2" s="(\d+)" customFormat="1">/.exec(out)?.[1];
  assert.ok(s0 && s1 && s0 !== s1 && Number(s0) >= 2 && Number(s1) >= 2, out);
  assert.ok(out.includes('<c r="A1" s="1"><v>1</v></c>') && out.includes('<c r="A2"><v>2</v></c>'));
  assert.deepEqual(changedEntries(base, bytes), ['xl/styles.xml', 'xl/workbook.xml', 'xl/worksheets/sheet1.xml']);
  const { meta: m } = await meta(bytes);
  assert.equal(m.styles[m.sheets[0].rows[1].s].font?.italic, true);
  assert.equal(m.styles[m.sheets[0].rows[0].s].font?.bold, true, 'the row kept its bold font');
});

test('colProps: <cols> ranges are split for changed columns and merged back when equal; a missing <cols> goes before <sheetData>', async () => {
  const head = '<sheetFormatPr defaultRowHeight="15"/><cols><col min="1" max="5" width="12" customWidth="1"/><col min="7" max="7" width="3" style="1" customWidth="1"/></cols>';
  const base = await makeXlsx({ sheets: [{ name: 'S1', xml: sheetXml(ROWS3, { head }) }] });
  const { bytes } = await save(base, [{ kind: 'colProps', sheet: 1, cols: [2, 3], width: 20 }]);
  assert.match(await part(bytes, 'xl/worksheets/sheet1.xml'),
    /<cols><col min="1" max="2" width="12" customWidth="1"\/><col min="3" max="4" width="20" customWidth="1"\/><col min="5" max="5" width="12" customWidth="1"\/><col min="7" max="7" width="3" style="1" customWidth="1"\/><\/cols>/);
  // Width back to 12 for C:D: the pieces are equal again and merge into one <col>.
  const { bytes: b2 } = await save(base, [{ kind: 'colProps', sheet: 1, cols: [2, 3], width: 20 }, { kind: 'colProps', sheet: 1, cols: [2, 3], width: 12 }]);
  assert.match(await part(b2, 'xl/worksheets/sheet1.xml'), /<cols><col min="1" max="5" width="12" customWidth="1"\/><col min="7"/);
  // A new column (F) between two ranges, and width null: G keeps its style and gets the default width, F:F without anything is dropped.
  const { bytes: b3 } = await save(base, [{ kind: 'colProps', sheet: 1, cols: [5], width: 8 }, { kind: 'colProps', sheet: 1, cols: [6], width: null }]);
  assert.match(await part(b3, 'xl/worksheets/sheet1.xml'), /<col min="1" max="5" width="12" customWidth="1"\/><col min="6" max="6" width="8" customWidth="1"\/><col min="7" max="7" style="1" width="9\.140625"\/><\/cols>/);
  const { bytes: b4 } = await save(base, [{ kind: 'colProps', sheet: 1, cols: [0, 1, 2, 3, 4], width: null }]);
  assert.match(await part(b4, 'xl/worksheets/sheet1.xml'), /<cols><col min="7" max="7" width="3" style="1" customWidth="1"\/><\/cols>/);
  const plain = await makeXlsx({ sheets: [{ name: 'S1', xml: sheetXml(ROWS3, { head: '<sheetFormatPr defaultRowHeight="15"/>' }) }] });
  const { bytes: b5 } = await save(plain, [{ kind: 'colProps', sheet: 1, cols: [1], width: 30.5 }]);
  assert.match(await part(b5, 'xl/worksheets/sheet1.xml'), /<sheetFormatPr defaultRowHeight="15"\/><cols><col min="2" max="2" width="30.5" customWidth="1"\/><\/cols><sheetData>/);
  const { meta: m } = await meta(b5);
  assert.ok(m.sheets[0].cols[1].w > m.sheets[0].cols[0]?.w || m.sheets[0].cols[1].w > 100);
  await assert.rejects(S.buildXlsx(plain, [{ kind: 'colProps', sheet: 1, cols: [0], width: 256 }]), isPatchError());
  await assert.rejects(S.buildXlsx(plain, [{ kind: 'colProps', sheet: 1, cols: [16384], width: 5 }]), isPatchError());
});

test('colProps: a style delta derives a column style; a new <col> for style only gets the default width (Excel hides a <col> without one)', async () => {
  const head = '<cols><col min="1" max="1" width="12" style="1" customWidth="1"/></cols>';
  const base = await makeXlsx({ sheets: [{ name: 'S1', xml: sheetXml(ROWS3, { head }) }] });
  const { bytes } = await save(base, [{ kind: 'colProps', sheet: 1, cols: [0, 1], style: [{ italic: true }] }]);
  const out = await part(bytes, 'xl/worksheets/sheet1.xml');
  const m = /<cols><col min="1" max="1" width="12" style="(\d+)" customWidth="1"\/><col min="2" max="2" style="(\d+)" width="9\.140625"\/><\/cols>/.exec(out);
  assert.ok(m && m[1] !== m[2] && Number(m[1]) >= 2, out);
  const { meta: mm } = await meta(bytes);
  assert.equal(mm.styles[mm.sheets[0].cols[1].s].font?.italic, true);
  assert.equal(mm.styles[mm.sheets[0].cols[0].s].font?.bold, true);
});

// ----- tab colour, sheet state -----

test('tabColor: <tabColor> is the first child of <sheetPr> (made when missing); a theme colour is replaced; null removes it', async () => {
  const withPr = sheetXml(ROWS3, { head: '<sheetPr codeName="Sheet1"><outlinePr summaryBelow="0"/></sheetPr><dimension ref="A1:C3"/>' });
  const withTheme = sheetXml(ROWS3, { head: '<sheetPr><tabColor theme="5" tint="0.4"/></sheetPr>' });
  const base = await makeXlsx({ sheets: [{ name: 'S1', xml: sheetXml(ROWS3, { head: '<dimension ref="A1:C3"/>' }) }, { name: 'S2', xml: withPr }, { name: 'S3', xml: withTheme }] });
  const ops = [{ kind: 'tabColor', sheet: 1, argb: 'FFFF0000' }, { kind: 'tabColor', sheet: 2, argb: 'FF00B050' }, { kind: 'tabColor', sheet: 3, argb: null }];
  const { bytes } = await save(base, ops);
  assert.match(await part(bytes, 'xl/worksheets/sheet1.xml'), /xmlns:r="[^"]+"><sheetPr><tabColor rgb="FFFF0000"\/><\/sheetPr><dimension/);
  assert.match(await part(bytes, 'xl/worksheets/sheet2.xml'), /<sheetPr codeName="Sheet1"><tabColor rgb="FF00B050"\/><outlinePr summaryBelow="0"\/><\/sheetPr>/);
  assert.match(await part(bytes, 'xl/worksheets/sheet3.xml'), /<sheetPr\/><sheetData>/);
  const { meta: m } = await meta(bytes);
  assert.equal(m.sheets[0].tabColor?.toUpperCase().slice(-6), 'FF0000');
  assert.equal(m.sheets[2].tabColor, undefined);
  await assert.rejects(S.buildXlsx(base, [{ kind: 'tabColor', sheet: 1, argb: 'red' }]), isPatchError());
});

test('sheetState: hide / unhide write the state attribute; hiding the active sheet moves activeTab and tabSelected to the next visible sheet', async () => {
  const sel = sheetXml(ROWS3, { head: '<sheetViews><sheetView tabSelected="1" workbookViewId="0"/></sheetViews>' });
  const view = sheetXml(ROWS3, { head: '<sheetViews><sheetView workbookViewId="0"/></sheetViews>' });
  const base = await makeXlsx({ view: ' activeTab="1"', sheets: [{ name: 'A', xml: view }, { name: 'B', xml: sel }, { name: 'C', xml: view, state: 'hidden' }, { name: 'D', xml: view }] });
  // Unhide C first: when B is hidden, C is the next visible sheet (in the other order D would be, as in Excel).
  const { bytes } = await save(base, [{ kind: 'sheetState', sheet: 3, state: 'visible' }, { kind: 'sheetState', sheet: 2, state: 'hidden' }]);
  const wb = await part(bytes, 'xl/workbook.xml');
  assert.match(wb, /<sheet name="B" sheetId="2" state="hidden" r:id="rId2"\/>/);
  assert.match(wb, /<sheet name="C" sheetId="3" r:id="rId3"\/>|<sheet name="C" sheetId="3" state="visible" r:id="rId3"\/>/);
  assert.match(wb, /activeTab="2"/, 'C (index 2) is visible now and is the next sheet');
  assert.match(await part(bytes, 'xl/worksheets/sheet2.xml'), /<sheetView workbookViewId="0"\/>/);
  assert.match(await part(bytes, 'xl/worksheets/sheet3.xml'), /<sheetView tabSelected="1" workbookViewId="0"\/>/);
  assert.deepEqual(changedEntries(base, bytes), ['xl/workbook.xml', 'xl/worksheets/sheet2.xml', 'xl/worksheets/sheet3.xml']);
  const { meta: m } = await meta(bytes);
  assert.deepEqual(m.sheets.map((s) => s.state), ['visible', 'hidden', 'visible', 'visible']);
  assert.equal(m.activeSheet, 2);
  // Not the active sheet: only workbook.xml changes.
  const { bytes: b2 } = await save(base, [{ kind: 'sheetState', sheet: 4, state: 'hidden' }]);
  assert.deepEqual(changedEntries(base, b2), ['xl/workbook.xml']);
});

test('sheetState: the last visible sheet cannot be hidden; a very hidden sheet is not changed', async () => {
  const base = await makeXlsx({ sheets: [{ name: 'A', xml: sheetXml(ROWS3) }, { name: 'B', xml: sheetXml(ROWS3), state: 'hidden' }, { name: 'C', xml: sheetXml(ROWS3), state: 'veryHidden' }] });
  await assert.rejects(S.buildXlsx(base, [{ kind: 'sheetState', sheet: 1, state: 'hidden' }]), isPatchError(/visible/));
  await assert.rejects(S.buildXlsx(base, [{ kind: 'sheetState', sheet: 3, state: 'visible' }]), isPatchError(/very hidden/));
  await S.buildXlsx(base, [{ kind: 'sheetState', sheet: 2, state: 'visible' }, { kind: 'sheetState', sheet: 1, state: 'hidden' }]);
});

// ----- sheet add / move -----

test('sheetAdd: a new worksheet part, relationship, content type, <sheet> at its index; localSheetId, activeTab and app.xml titles follow', async () => {
  const names = '<definedName name="_xlnm.Print_Area" localSheetId="1">B!$A$1:$C$3</definedName><definedName name="G">A!$A$1</definedName>';
  const base = await makeXlsx({ view: ' activeTab="1"', names, sheets: [{ name: 'A', xml: sheetXml(ROWS3) }, { name: 'B', xml: sheetXml(ROWS3) }] });
  const ops = [{ kind: 'sheetAdd', sheet: 7, name: 'New one', index: 1 }, { kind: 'cells', sheet: 7, cells: [[1, 1, { value: { t: 'n', v: 42 } }]] }];
  const { bytes } = await save(base, ops, [{ sheet: 7, r: 1, c: 1, value: { t: 'n', v: 42 } }]);
  assert.deepEqual(changedEntries(base, bytes), ['+xl/worksheets/sheet3.xml', '[Content_Types].xml', 'docProps/app.xml', 'xl/_rels/workbook.xml.rels', 'xl/workbook.xml']);
  const wb = await part(bytes, 'xl/workbook.xml');
  const rid = /<sheet name="New one" sheetId="7" r:id="(rId\d+)"\/>/.exec(wb)?.[1];
  assert.ok(rid, wb);
  assert.match(wb, /<sheet name="A"[^>]*\/><sheet name="New one"[^>]*\/><sheet name="B"/);
  assert.match(wb, /localSheetId="2">B!\$A\$1:\$C\$3/);
  assert.match(wb, /activeTab="2"/);
  assert.match(await part(bytes, 'xl/_rels/workbook.xml.rels'), new RegExp(`<Relationship Id="${rid}" Type="${REL}/worksheet" Target="worksheets/sheet3.xml"/>`));
  assert.match(await part(bytes, '[Content_Types].xml'), /<Override PartName="\/xl\/worksheets\/sheet3.xml" ContentType="application\/vnd.openxmlformats-officedocument.spreadsheetml.worksheet\+xml"\/>/);
  const app = await part(bytes, 'docProps/app.xml');
  assert.match(app, /<vt:i4>3<\/vt:i4>/);
  assert.match(app, /<vt:vector size="3" baseType="lpstr"><vt:lpstr>A<\/vt:lpstr><vt:lpstr>New one<\/vt:lpstr><vt:lpstr>B<\/vt:lpstr><\/vt:vector>/);
  const { model, meta: m } = await meta(bytes);
  assert.deepEqual(m.sheets.map((s) => s.name), ['A', 'New one', 'B']);
  assert.equal(model.getRows(1, 0, 3).rows.find((r) => r.r === 1)?.cells.find((c) => c.c === 1)?.v, 42);
  // A second sheet in the same journal gets the next free part name.
  const { bytes: b2 } = await save(base, [{ kind: 'sheetAdd', sheet: 3, name: 'X', index: 2 }, { kind: 'sheetAdd', sheet: 4, name: 'Y', index: 0 }]);
  assert.deepEqual(changedEntries(base, b2).filter((n) => n.startsWith('+')), ['+xl/worksheets/sheet3.xml', '+xl/worksheets/sheet4.xml']);
  assert.deepEqual((await meta(b2)).meta.sheets.map((s) => s.name), ['Y', 'A', 'B', 'X']);
});

test('sheetAdd: refused for a bad or duplicate name, a used sheetId or an index outside the tabs', async () => {
  const base = await makeXlsx({ sheets: [{ name: 'Data', xml: sheetXml(ROWS3) }] });
  for (const name of ['data', '', 'a/b', 'x'.repeat(32), 'History', "'lead", 'a[1]']) {
    await assert.rejects(S.buildXlsx(base, [{ kind: 'sheetAdd', sheet: 2, name, index: 1 }]), isPatchError(), name);
  }
  await assert.rejects(S.buildXlsx(base, [{ kind: 'sheetAdd', sheet: 1, name: 'Other', index: 1 }]), isPatchError(/id/));
  await assert.rejects(S.buildXlsx(base, [{ kind: 'sheetAdd', sheet: 2, name: 'Other', index: 2 }]), isPatchError());
  await assert.rejects(S.buildXlsx(base, [{ kind: 'sheetAdd', sheet: 2, name: 'Other', index: -1 }]), isPatchError());
});

test('sheetMove: <sheet> order, localSheetId, activeTab, firstSheet and app.xml titles follow the moved sheets; sheet parts stay byte-identical', async () => {
  const names = '<definedName name="L0" localSheetId="0">A!$A$1</definedName><definedName name="L2" localSheetId="2">C!$A$1</definedName><definedName name="G">B!$A$1</definedName>';
  const base = await makeXlsx({ view: ' firstSheet="1" activeTab="2"', names, sheets: ['A', 'B', 'C', 'D'].map((name) => ({ name, xml: sheetXml(ROWS3) })) });
  const { bytes } = await save(base, [{ kind: 'sheetMove', sheet: 1, index: 3 }]); // A to the end: B C D A
  assert.deepEqual(changedEntries(base, bytes), ['docProps/app.xml', 'xl/workbook.xml']);
  const wb = await part(bytes, 'xl/workbook.xml');
  assert.match(wb, /<sheet name="B"[^>]*\/><sheet name="C"[^>]*\/><sheet name="D"[^>]*\/><sheet name="A"[^>]*\/>/);
  assert.match(wb, /name="L0" localSheetId="3"/);
  assert.match(wb, /name="L2" localSheetId="1"/);
  assert.match(wb, /firstSheet="0" activeTab="1"/);
  assert.match(await part(bytes, 'docProps/app.xml'), /<vt:lpstr>B<\/vt:lpstr><vt:lpstr>C<\/vt:lpstr><vt:lpstr>D<\/vt:lpstr><vt:lpstr>A<\/vt:lpstr>/);
  const { meta: m } = await meta(bytes);
  assert.deepEqual(m.sheets.map((s) => s.name), ['B', 'C', 'D', 'A']);
  assert.equal(m.activeSheet, 1);
  // Two moves in one journal apply in order; a move to the same index changes nothing.
  const { bytes: b2 } = await save(base, [{ kind: 'sheetMove', sheet: 4, index: 0 }, { kind: 'sheetMove', sheet: 2, index: 3 }]); // D A C B
  assert.deepEqual((await meta(b2)).meta.sheets.map((s) => s.name), ['D', 'A', 'C', 'B']);
  const same = await S.buildXlsx(base, [{ kind: 'sheetMove', sheet: 2, index: 1 }]);
  assert.equal(same.bytes, base);
  await assert.rejects(S.buildXlsx(base, [{ kind: 'sheetMove', sheet: 2, index: 4 }]), isPatchError());
});

test('sheetMove: refused when it changes a 3D reference span (cells and defined names); a 3D span it does not change is fine', async () => {
  const sheets = ['A', 'B', 'C', 'D'].map((name) => ({ name, xml: sheetXml(ROWS3) }));
  sheets[3].xml = sheetXml('<row r="1"><c r="A1"><f>SUM(A:C!A1)</f><v>1</v></c></row>');
  const base = await makeXlsx({ sheets });
  await assert.rejects(S.buildXlsx(base, [{ kind: 'sheetMove', sheet: 3, index: 3 }]), isPatchError(/3D|A:C/)); // C moves out of A:C
  await S.buildXlsx(base, [{ kind: 'sheetMove', sheet: 4, index: 0 }]); // D moves, A:C stays the same
  const named = await makeXlsx({ names: '<definedName name="T">SUM(B:C!$A$1)</definedName>', sheets: ['A', 'B', 'C'].map((name) => ({ name, xml: sheetXml(ROWS3) })) });
  await assert.rejects(S.buildXlsx(named, [{ kind: 'sheetMove', sheet: 1, index: 1 }]), isPatchError()); // A moves into B:C
  // A 3D formula written by the same journal counts too.
  const plain = await makeXlsx({ sheets: ['A', 'B', 'C'].map((name) => ({ name, xml: sheetXml(ROWS3) })) });
  await assert.rejects(S.buildXlsx(plain, [{ kind: 'cells', sheet: 1, cells: [[5, 0, { formula: 'SUM(B:C!A1)' }]] }, { kind: 'sheetMove', sheet: 1, index: 1 }]), isPatchError());
});

// ----- still refused, verify -----

test('V1: a part outside the op set must stay byte-identical; V3: the structure read back must match the ops', async () => {
  const base = await makeXlsx({ sheets: [{ name: 'A', xml: sheetXml(ROWS3) }, { name: 'B', xml: sheetXml(ROWS3) }] });
  const ops = [{ kind: 'merge', sheet: 1, range: R(4, 0, 4, 1) }, { kind: 'tabColor', sheet: 1, argb: 'FF0000FF' }, { kind: 'rowProps', sheet: 1, rows: [1], height: 40 }, { kind: 'colProps', sheet: 1, cols: [2], width: 9 }];
  const { bytes } = await save(base, ops);
  const s1 = await part(bytes, 'xl/worksheets/sheet1.xml');
  // V1: sheet B (not in any op) changed.
  await assert.rejects(S.verifyXlsx(base, await tamper(bytes, { 'xl/worksheets/sheet2.xml': (await part(base, 'xl/worksheets/sheet2.xml')).replace('<v>4</v>', '<v>5</v>') }), ops, []), isVerify('V1'));
  // V3: a wrong merge, a lost tab colour, a wrong height, a wrong width.
  for (const [from, to] of [['A5:B5', 'A5:C5'], ['<tabColor rgb="FF0000FF"/>', ''], ['ht="40"', 'ht="41"'], ['width="9"', 'width="10"']]) {
    assert.ok(s1.includes(from), from);
    await assert.rejects(S.verifyXlsx(base, await tamper(bytes, { 'xl/worksheets/sheet1.xml': s1.replace(from, to) }), ops, []), isVerify('V3'), from);
  }
  // V3 workbook: sheet order and state.
  const mv = [{ kind: 'sheetMove', sheet: 2, index: 0 }, { kind: 'sheetState', sheet: 1, state: 'hidden' }];
  const { bytes: b2 } = await save(base, mv);
  const wb = await part(b2, 'xl/workbook.xml');
  const swapped = wb.replace(/(<sheet name="B"[^>]*\/>)(<sheet name="A"[^>]*\/>)/, '$2$1');
  assert.notEqual(swapped, wb);
  await assert.rejects(S.verifyXlsx(base, await tamper(b2, { 'xl/workbook.xml': swapped }), mv, []), isVerify('V3'));
  await assert.rejects(S.verifyXlsx(base, await tamper(b2, { 'xl/workbook.xml': wb.replace(' state="hidden"', '') }), mv, []), isVerify('V3'));
  // An added part must be the new sheet: an extra part is still refused.
  const add = [{ kind: 'sheetAdd', sheet: 9, name: 'N', index: 2 }];
  const { bytes: b3 } = await save(base, add);
  const extra = (await S.writeZip(S.parseZip(b3), new Map(), { added: [{ name: 'x.xml', parts: [Buffer.from('<x/>')] }] })).bytes;
  await assert.rejects(S.verifyXlsx(base, extra, add, []), isVerify('V1'));
});

test('a big sheet part (row-by-row V2) with merge, rowProps, colProps and tabColor: head and tail changes pass, a change in an untouched row is caught', async () => {
  const old = S.verifyTuning.fullParseBytes;
  S.verifyTuning.fullParseBytes = 1000;
  try {
    let rows = '';
    for (let r = 1; r <= 200; r++) rows += `<row r="${r}"><c r="A${r}"><v>${r}</v></c><c r="B${r}"><v>${r * 2}</v></c></row>`;
    const base = await makeXlsx({ sheets: [{ name: 'A', xml: sheetXml(rows, { head: '<dimension ref="A1:B200"/>', tail: '<pageMargins left="0.7" right="0.7" top="0.75" bottom="0.75" header="0.3" footer="0.3"/>' }) }] });
    const ops = [{ kind: 'merge', sheet: 1, range: R(9, 0, 10, 1) }, { kind: 'rowProps', sheet: 1, rows: [50], height: 18 }, { kind: 'colProps', sheet: 1, cols: [0], width: 20 }, { kind: 'tabColor', sheet: 1, argb: 'FF112233' }];
    const { bytes } = await save(base, ops, [], { deep: false });
    const text = await part(bytes, 'xl/worksheets/sheet1.xml');
    await assert.rejects(S.verifyXlsx(base, await tamper(bytes, { 'xl/worksheets/sheet1.xml': text.replace('<v>60</v>', '<v>61</v>') }), ops, [], { deep: false }), /changed outside the edited rows/);
    await assert.rejects(S.verifyXlsx(base, await tamper(bytes, { 'xl/worksheets/sheet1.xml': text.replace('<pageMargins', '<pageMargin') }), ops, [], { deep: false }), isVerify('V2'));
  } finally {
    S.verifyTuning.fullParseBytes = old;
  }
});

test('samples: every S3a op on styled.xlsx and the xlsx-save fixtures saves, verifies and reloads', async () => {
  const files = ['styled.xlsx', 'xlsx-save/objects.xlsx', 'xlsx-save/formulas.xlsx', 'xlsx-save/comments.xlsx', 'xlsx-save/formatting.xlsx'];
  for (const file of files) {
    const base = fs.readFileSync(path.join(__dirname, '..', 'samples', file));
    const { meta: m0 } = await meta(base);
    const ids = m0.sheets.map((s) => Number(String(s.id).slice(1)));
    const visible = m0.sheets.filter((s) => s.state === 'visible').map((s) => Number(String(s.id).slice(1)));
    const free = Math.max(...ids) + 1;
    const ops = [
      { kind: 'rowProps', sheet: visible[0], rows: [40], height: 25 },
      { kind: 'colProps', sheet: visible[0], cols: [20], width: 15 },
      { kind: 'merge', sheet: visible[0], range: R(60, 20, 61, 22) },
      { kind: 'tabColor', sheet: visible[0], argb: 'FF7030A0' },
      { kind: 'sheetAdd', sheet: free, name: 'Added', index: 1 },
      { kind: 'sheetMove', sheet: visible[0], index: m0.sheets.length },
    ];
    if (visible.length > 1) ops.push({ kind: 'sheetState', sheet: visible[1], state: 'hidden' });
    const { bytes } = await save(base, ops);
    const { meta: m } = await meta(bytes);
    assert.equal(m.sheets.length, m0.sheets.length + 1, file);
    assert.equal(m.sheets[m.sheets.length - 1].name, m0.sheets.find((s) => Number(String(s.id).slice(1)) === visible[0]).name, file);
    assert.ok(m.sheets[m.sheets.length - 1].merges.some((g) => g.r0 === 60 && g.c0 === 20 && g.r1 === 61 && g.c1 === 22), file);
  }
});

// ===== S3b: insert / delete rows and columns, sort, sheet rename / delete / duplicate =====
// References in every part move through the S1 shifter (the same functions as the display); what Excel would not do
// the same way is refused at save (PatchError, nothing written). V3s replays the ops on the original file and reads the
// result back. Ops are made by hand (S2b builds the planners in parallel).

/** The bytes with extra parts (name -> text), content type overrides and sheet relationships (sheet number -> rels xml body). */
async function withParts(bytes, { files = {}, overrides = [], rels = {}, defaults = [] } = {}) {
  const zip = await JSZip.loadAsync(bytes);
  for (const [name, text] of Object.entries(files)) zip.file(name, text);
  for (const [n, body] of Object.entries(rels)) {
    zip.file(`xl/worksheets/_rels/sheet${n}.xml.rels`, `${DECL}<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">${body}</Relationships>`);
  }
  if (overrides.length || defaults.length) {
    let ct = await zip.file('[Content_Types].xml').async('string');
    ct = ct.replace('</Types>', `${overrides.map(([p, t]) => `<Override PartName="${p}" ContentType="${t}"/>`).join('')}</Types>`);
    ct = ct.replace('<Default Extension="xml"', `${defaults.map(([e, t]) => `<Default Extension="${e}" ContentType="${t}"/>`).join('')}<Default Extension="xml"`);
    zip.file('[Content_Types].xml', ct);
  }
  return zip.generateAsync({ type: 'nodebuffer', compression: 'DEFLATE' });
}

const MARGINS = '<pageMargins left="0.7" right="0.7" top="0.75" bottom="0.75" header="0.3" footer="0.3"/>';
const D_HEAD = '<sheetPr><tabColor rgb="FF00FF00"/></sheetPr><dimension ref="A1:H12"/><sheetViews><sheetView tabSelected="1" workbookViewId="0">' +
  '<pane ySplit="2" topLeftCell="A3" activePane="bottomLeft" state="frozen"/><selection pane="bottomLeft" activeCell="C5" sqref="C5:D6"/></sheetView></sheetViews>' +
  '<sheetFormatPr defaultRowHeight="15"/><cols><col min="2" max="4" width="12" customWidth="1"/></cols>';
const D_ROWS = '<row r="1" spans="1:3"><c r="A1"><v>1</v></c><c r="B1"><v>2</v></c><c r="C1"><v>3</v></c></row>' +
  '<row r="5" spans="3:5" ht="20" customHeight="1"><c r="C5"><v>5</v></c><c r="D5"><f>C5*2</f><v>10</v></c><c r="E5"><f>SUM(C5:C10)</f><v>21</v></c></row>' +
  '<row r="6"><c r="C6"><v>6</v></c><c r="D6"><f t="shared" ref="D6:D8" si="0">C6+$A$1</f><v>7</v></c></row>' +
  '<row r="7"><c r="D7"><f t="shared" si="0"/><v>1</v></c></row>' +
  '<row r="8"><c r="D8"><f t="shared" si="0"/><v>1</v></c></row>' +
  '<row r="10"><c r="C10"><v>10</v></c></row>' +
  '<row r="12"><c r="H12" t="s"><v>0</v></c></row>';
const D_TAIL = '<mergeCells count="1"><mergeCell ref="C11:D11"/></mergeCells>' +
  '<conditionalFormatting sqref="C5:C10"><cfRule type="expression" priority="1"><formula>C5&gt;$A$1</formula></cfRule></conditionalFormatting>' +
  '<dataValidations count="1"><dataValidation type="list" allowBlank="1" sqref="E5:E10"><formula1>$A$1:$A$3</formula1></dataValidation></dataValidations>' +
  `<hyperlinks><hyperlink ref="C10" location="F!A1" display="go"/></hyperlinks>${MARGINS}` +
  '<ignoredErrors><ignoredError sqref="C5:C10" numberStoredAsText="1"/></ignoredErrors>';
const F_ROWS = '<row r="1"><c r="A1"><f>D!C5</f><v>5</v></c></row><row r="2"><c r="A2"><f>SUM(D!C5:C10)</f><v>21</v></c></row>' +
  "<row r=\"3\"><c r=\"A3\"><f>'My Data'!A1</f><v>1</v></c></row><row r=\"4\"><c r=\"A4\"><f>D!$C$10</f><v>10</v></c></row>" +
  '<row r="5"><c r="A5"><f>LEN("D!C5")</f><v>4</v></c></row>';
const SRT_ROWS = '<row r="1"><c r="A1" t="s"><v>0</v></c><c r="C1"><v>100</v></c></row>' +
  '<row r="2"><c r="A2"><v>3</v></c><c r="B2"><f>A2*10</f><v>30</v></c><c r="C2"><v>200</v></c></row>' +
  '<row r="3"><c r="A3"><v>1</v></c><c r="B3"><f>A3*10+Srt!$C$1</f><v>110</v></c><c r="C3"><v>300</v></c></row>' +
  '<row r="4"><c r="A4"><v>2</v></c><c r="B4"><f>A4*10</f><v>20</v></c><c r="C4"><v>400</v></c></row>';
const W_NAMES = '<definedName name="_xlnm.Print_Area" localSheetId="0">D!$A$1:$H$12</definedName><definedName name="Abs">D!$C$5:$C$10</definedName><definedName name="Rel">D!C5</definedName>';

/** D (id 1, every reference site), F (id 2, formulas into D), 'My Data' (id 3), Srt (id 4, for sort). */
function wBook(o = {}) {
  return makeXlsx({
    sheets: [
      { name: 'D', xml: sheetXml(o.dRows ?? D_ROWS, { head: D_HEAD, tail: o.dTail ?? D_TAIL }) },
      { name: 'F', xml: sheetXml(o.fRows ?? F_ROWS, { tail: o.fTail ?? '' }) },
      { name: 'My Data', xml: sheetXml('<row r="1"><c r="A1"><v>1</v></c></row>') },
      { name: 'Srt', xml: sheetXml(SRT_ROWS, { tail: '<hyperlinks><hyperlink ref="A3" location="D!A1"/></hyperlinks>' }) },
    ],
    names: o.names ?? W_NAMES,
    view: o.view,
  });
}

const ins = (kind, sheet, at, count) => ({ kind, sheet, at, count });

test('insertRows / deleteRows: a reference in a colour scale, data bar or icon threshold moves, a number stays', async () => {
  const cfvo = '<cfvo type="num" val="$D$5"/><cfvo type="percent" val="5"/><cfvo type="formula" val="SUM($C$5:$C$10)"/>';
  const base = await wBook({
    dTail: `<conditionalFormatting sqref="C5:C10"><cfRule type="iconSet" priority="1"><iconSet iconSet="3Arrows">${cfvo}</iconSet></cfRule></conditionalFormatting>${MARGINS}`,
  });
  for (const [kind, d5, sum] of [['insertRows', '$D$7', 'SUM($C$7:$C$12)'], ['deleteRows', '$D$3', 'SUM($C$3:$C$8)']]) {
    const { bytes } = await save(base, [ins(kind, 1, 2, 2)]);
    const d = await part(bytes, 'xl/worksheets/sheet1.xml');
    assert.deepEqual([...d.matchAll(/<cfvo [^>]*val="([^"]*)"/g)].map((m) => m[1]), [d5, '5', sum], kind);
  }
});

test('insertRows: cells, rows, formulas on every sheet, shared groups, names, merges, CF, DV, hyperlinks, pane, selection, dimension, ignoredErrors move; untouched parts and rows stay byte-identical', async () => {
  const base = await wBook();
  const { bytes } = await save(base, [ins('insertRows', 1, 2, 2)]);
  assert.deepEqual(changedEntries(base, bytes), ['xl/workbook.xml', 'xl/worksheets/sheet1.xml', 'xl/worksheets/sheet2.xml']);
  const d = await part(bytes, 'xl/worksheets/sheet1.xml');
  assert.ok(d.includes('<row r="1" spans="1:3"><c r="A1"><v>1</v></c><c r="B1"><v>2</v></c><c r="C1"><v>3</v></c></row>'), 'a row above the insert keeps its bytes');
  assert.ok(d.includes('<row r="7" spans="3:5" ht="20" customHeight="1"><c r="C7"><v>5</v></c><c r="D7"><f>C7*2</f><v>10</v></c><c r="E7"><f>SUM(C7:C12)</f><v>21</v></c></row>'), d);
  assert.ok(d.includes('<c r="D8"><f t="shared" ref="D8:D10" si="0">C8+$A$1</f><v>7</v></c>'), 'the shared group moves and stays shared');
  assert.ok(d.includes('<row r="9"><c r="D9"><f t="shared" si="0"/><v>1</v></c></row>'));
  assert.ok(d.includes('<row r="12"><c r="C12"><v>10</v></c></row>') && d.includes('<row r="14"><c r="H14" t="s"><v>0</v></c></row>'));
  assert.match(d, /<dimension ref="A1:H14"\/>/);
  assert.match(d, /<pane ySplit="2" topLeftCell="A3" activePane="bottomLeft" state="frozen"\/><selection pane="bottomLeft" activeCell="C7" sqref="C7:D8"\/>/);
  assert.match(d, /<mergeCell ref="C13:D13"\/>/);
  assert.match(d, /<conditionalFormatting sqref="C7:C12"><cfRule type="expression" priority="1"><formula>C7&gt;\$A\$1<\/formula>/);
  assert.match(d, /<dataValidation type="list" allowBlank="1" sqref="E7:E12"><formula1>\$A\$1:\$A\$5<\/formula1>/);
  assert.match(d, /<hyperlink ref="C12" location="F!A1" display="go"\/>/);
  assert.match(d, /<ignoredError sqref="C7:C12" numberStoredAsText="1"\/>/);
  assert.match(d, /<tabColor rgb="FF00FF00"\/>/);
  const f = await part(bytes, 'xl/worksheets/sheet2.xml');
  for (const text of ['<f>D!C7</f>', '<f>SUM(D!C7:C12)</f>', "<f>'My Data'!A1</f>", '<f>D!$C$12</f>', '<f>LEN("D!C5")</f>']) assert.ok(f.includes(text), text);
  const wb = await part(bytes, 'xl/workbook.xml');
  assert.match(wb, /<definedName name="_xlnm.Print_Area" localSheetId="0">D!\$A\$1:\$H\$14<\/definedName><definedName name="Abs">D!\$C\$7:\$C\$12<\/definedName><definedName name="Rel">D!C5<\/definedName>/);
  const { model, meta: m } = await meta(bytes);
  assert.deepEqual(m.sheets[0].merges, [R(12, 2, 12, 3)]);
  assert.equal(model.getRows(0, 6, 7).rows[0].cells.find((c) => c.c === 3).f, 'C7*2');
});

test('deleteRows: a reference into the deleted rows is refused with where it is; shrinking ranges, a deleted shared master and a deleted merge row are written like Excel', async () => {
  const base = await wBook();
  await assert.rejects(S.buildXlsx(base, [ins('deleteRows', 1, 9, 1)]), isPatchError(/F!A4/));
  await assert.rejects(S.buildXlsx(base, [ins('deleteRows', 1, 3, 2)]), isPatchError(/F!A1/));
  const { bytes } = await save(base, [ins('deleteRows', 1, 5, 1)]);
  const d = await part(bytes, 'xl/worksheets/sheet1.xml');
  assert.ok(d.includes('<c r="E5"><f>SUM(C5:C9)</f>'), d);
  assert.ok(d.includes('<row r="6"><c r="D6"><f t="shared" ref="D6:D7" si="0">C6+$A$1</f><v>1</v></c></row>'), 'the next cell becomes the master');
  assert.ok(d.includes('<row r="7"><c r="D7"><f t="shared" si="0"/><v>1</v></c></row>'));
  assert.ok(!d.includes('<v>6</v>'), 'the deleted row is gone');
  assert.match(d, /<mergeCell ref="C10:D10"\/>/);
  assert.match(d, /<conditionalFormatting sqref="C5:C9">/);
  assert.match(d, /<dataValidation type="list" allowBlank="1" sqref="E5:E9"><formula1>\$A\$1:\$A\$3<\/formula1>/);
  assert.match(d, /<hyperlink ref="C9" location="F!A1"/);
  assert.match(d, /<dimension ref="A1:H11"\/>/);
  assert.match(await part(bytes, 'xl/worksheets/sheet2.xml'), /<f>SUM\(D!C5:C9\)<\/f>.*<f>D!\$C\$9<\/f>/s);
  // The last row: the cell goes, nothing refers to it.
  const { bytes: b2 } = await save(base, [ins('deleteRows', 1, 11, 1)]);
  const d2 = await part(b2, 'xl/worksheets/sheet1.xml');
  assert.ok(!d2.includes('H12') && !d2.includes('<row r="12"'), d2);
  assert.match(d2, /<dimension ref="A1:H11"\/>/);
  // A merged range that loses all but one cell is dropped (and <mergeCells> with it).
  const { bytes: b3 } = await save(base, [ins('deleteRows', 1, 10, 1)]);
  assert.ok(!(await part(b3, 'xl/worksheets/sheet1.xml')).includes('mergeCell'));
});

test('insertRows inside a shared group writes every cell out (de-share); the group range and CF grow like Excel', async () => {
  const base = await wBook();
  const { bytes } = await save(base, [ins('insertRows', 1, 6, 1)]);
  const d = await part(bytes, 'xl/worksheets/sheet1.xml');
  assert.ok(!d.includes('t="shared"'), d);
  assert.ok(d.includes('<c r="D6"><f>C6+$A$1</f><v>7</v></c>') && d.includes('<c r="D8"><f>C8+$A$1</f><v>1</v></c>') && d.includes('<c r="D9"><f>C9+$A$1</f><v>1</v></c>'), d);
  assert.ok(d.includes('<f>SUM(C5:C11)</f>'));
  assert.match(d, /<conditionalFormatting sqref="C5:C11">/);
  assert.match(d, /<mergeCell ref="C12:D12"\/>/);
});

test('insertCols / deleteCols: cells and <cols> ranges move, row spans are dropped, formulas and names follow; a reference into a deleted column is refused', async () => {
  const base = await wBook();
  const { bytes } = await save(base, [ins('insertCols', 1, 1, 1)]);
  const d = await part(bytes, 'xl/worksheets/sheet1.xml');
  assert.match(d, /<cols><col min="3" max="5" width="12" customWidth="1"\/><\/cols>/);
  assert.ok(d.includes('<row r="1"><c r="A1"><v>1</v></c><c r="C1"><v>2</v></c><c r="D1"><v>3</v></c></row>'), d);
  assert.ok(d.includes('<c r="E6"><f t="shared" ref="E6:E8" si="0">D6+$A$1</f>'), d);
  assert.match(d, /<dimension ref="A1:I12"\/>/);
  assert.match(d, /activeCell="D5" sqref="D5:E6"/);
  assert.match(d, /<mergeCell ref="D11:E11"\/>/);
  assert.match(d, /<conditionalFormatting sqref="D5:D10"><cfRule type="expression" priority="1"><formula>D5&gt;\$A\$1<\/formula>/);
  assert.match(d, /<hyperlink ref="D10"/);
  assert.ok((await part(bytes, 'xl/worksheets/sheet2.xml')).includes('<f>D!D5</f>'));
  assert.match(await part(bytes, 'xl/workbook.xml'), /<definedName name="Abs">D!\$D\$5:\$D\$10<\/definedName>/);
  const { bytes: b2 } = await save(base, [ins('deleteCols', 1, 7, 1)]);
  const d2 = await part(b2, 'xl/worksheets/sheet1.xml');
  assert.ok(!d2.includes('H12'));
  assert.match(d2, /<dimension ref="A1:G12"\/>/);
  assert.match(d2, /<cols><col min="2" max="4" width="12" customWidth="1"\/><\/cols>/);
  await assert.rejects(S.buildXlsx(base, [ins('deleteCols', 1, 2, 1)]), isPatchError(/F!A1/));
  // Deleting a column inside <cols> shrinks the range.
  const { bytes: b3 } = await save(await wBook({ fRows: '', names: '' }), [ins('deleteCols', 1, 1, 1)]);
  assert.match(await part(b3, 'xl/worksheets/sheet1.xml'), /<cols><col min="2" max="3" width="12" customWidth="1"\/><\/cols>/);
});

/** Sheet O (id 1) with an autofilter, a note (comments + VML), a table and a drawing; sheet P (id 2). */
async function objectsBook({ anchor = 'twoCellAnchor', threaded = false, pRows } = {}) {
  const rows = '<row r="1"><c r="A1" t="s"><v>0</v></c><c r="B1" t="s"><v>0</v></c><c r="C1" t="s"><v>0</v></c></row>' +
    '<row r="2"><c r="A2"><v>1</v></c></row><row r="3"><c r="B3"><v>2</v></c></row><row r="4"><c r="C4"><v>3</v></c></row>' +
    '<row r="8"><c r="E8" t="inlineStr"><is><t>a</t></is></c><c r="F8" t="inlineStr"><is><t>b</t></is></c></row>' +
    '<row r="9"><c r="E9"><v>1</v></c><c r="F9"><v>2</v></c></row><row r="10"><c r="E10"><v>3</v></c><c r="F10"><v>4</v></c></row>';
  const tail = '<autoFilter ref="A1:C4"><filterColumn colId="2"><filters><filter val="3"/></filters></filterColumn></autoFilter>' +
    `${MARGINS}<drawing r:id="rIdDr"/><legacyDrawing r:id="rIdVm"/><tableParts count="1"><tablePart r:id="rIdTb"/></tableParts>`;
  const base = await makeXlsx({
    sheets: [{ name: 'O', xml: sheetXml(rows, { tail }) }, { name: 'P', xml: sheetXml(pRows ?? '<row r="1"><c r="A1"><f>SUM(O!E9:E10)+O!B3</f><v>6</v></c></row>') }],
    names: '<definedName name="_xlnm._FilterDatabase" localSheetId="0" hidden="1">O!$A$1:$C$4</definedName>',
  });
  const XDR = 'http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing';
  const A = 'http://schemas.openxmlformats.org/drawingml/2006/main';
  const shape = '<xdr:sp macro="" textlink=""><xdr:nvSpPr><xdr:cNvPr id="2" name="Rectangle 1"/><xdr:cNvSpPr/></xdr:nvSpPr><xdr:spPr>' +
    '<a:prstGeom prst="rect"><a:avLst/></a:prstGeom></xdr:spPr></xdr:sp><xdr:clientData/>';
  const pos = (tag, c, r) => `<xdr:${tag}><xdr:col>${c}</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>${r}</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:${tag}>`;
  const anchorXml = anchor === 'twoCellAnchor'
    ? `<xdr:twoCellAnchor>${pos('from', 4, 12)}${pos('to', 6, 15)}${shape}</xdr:twoCellAnchor>`
    : `<xdr:oneCellAnchor>${pos('from', 4, 12)}<xdr:ext cx="1000000" cy="500000"/>${shape}</xdr:oneCellAnchor>`;
  const vml = '<xml xmlns:v="urn:schemas-microsoft-com:vml" xmlns:o="urn:schemas-microsoft-com:office:office" xmlns:x="urn:schemas-microsoft-com:office:excel">' +
    '<o:shapelayout v:ext="edit"><o:idmap v:ext="edit" data="1"/></o:shapelayout>' +
    '<v:shapetype id="_x0000_t202" coordsize="21600,21600" o:spt="202" path="m,l,21600r21600,l21600,xe"><v:stroke joinstyle="miter"/><v:path gradientshapeok="t" o:connecttype="rect"/></v:shapetype>' +
    '<v:shape id="_x0000_s1025" type="#_x0000_t202" style="position:absolute;margin-left:107pt;margin-top:24pt;width:108pt;height:59.25pt;z-index:1;visibility:hidden" fillcolor="#ffffe1" o:insetmode="auto">' +
    '<v:fill color2="#ffffe1"/><v:textbox style="mso-direction-alt:auto"><div style="text-align:left"></div></v:textbox>' +
    '<x:ClientData ObjectType="Note"><x:MoveWithCells/><x:SizeWithCells/><x:Anchor>\n    2, 15, 1, 10, 4, 15, 5, 4</x:Anchor><x:AutoFill>False</x:AutoFill><x:Row>2</x:Row><x:Column>1</x:Column></x:ClientData></v:shape></xml>';
  return withParts(base, {
    files: {
      'xl/drawings/drawing1.xml': `${DECL}<xdr:wsDr xmlns:xdr="${XDR}" xmlns:a="${A}">${anchorXml}</xdr:wsDr>`,
      'xl/drawings/vmlDrawing1.vml': vml,
      'xl/comments1.xml': `${DECL}<comments xmlns="${NS_MAIN}"><authors><author>me</author></authors><commentList><comment ref="B3" authorId="0"><text><t>note</t></text></comment></commentList></comments>`,
      'xl/tables/table1.xml': `${DECL}<table xmlns="${NS_MAIN}" id="1" name="T1" displayName="T1" ref="E8:F10"><autoFilter ref="E8:F10"/><tableColumns count="2">` +
        '<tableColumn id="1" name="a"/><tableColumn id="2" name="b"><calculatedColumnFormula>O!$A$2*2</calculatedColumnFormula></tableColumn></tableColumns></table>',
      ...(threaded ? { 'xl/threadedComments/threadedComment1.xml': `${DECL}<ThreadedComments xmlns="http://schemas.microsoft.com/office/spreadsheetml/2018/threadedcomments"/>` } : {}),
    },
    overrides: [
      ['/xl/drawings/drawing1.xml', 'application/vnd.openxmlformats-officedocument.drawing+xml'],
      ['/xl/comments1.xml', `${CT}.comments+xml`],
      ['/xl/tables/table1.xml', `${CT}.table+xml`],
    ],
    defaults: [['vml', 'application/vnd.openxmlformats-officedocument.vmlDrawing']],
    rels: {
      1: `<Relationship Id="rIdDr" Type="${REL}/drawing" Target="../drawings/drawing1.xml"/>` +
        `<Relationship Id="rIdVm" Type="${REL}/vmlDrawing" Target="../drawings/vmlDrawing1.vml"/>` +
        `<Relationship Id="rIdCm" Type="${REL}/comments" Target="../comments1.xml"/>` +
        `<Relationship Id="rIdTb" Type="${REL}/table" Target="../tables/table1.xml"/>` +
        (threaded ? '<Relationship Id="rIdTh" Type="http://schemas.microsoft.com/office/2017/10/relationships/threadedComment" Target="../threadedComments/threadedComment1.xml"/>' : ''),
    },
  });
}

test('insertRows / insertCols: autofilter (and its colId), notes (comments + VML anchor), a table below / right of the point and a two-cell drawing move', async () => {
  const base = await objectsBook();
  const { bytes } = await save(base, [ins('insertRows', 1, 0, 1)]);
  const o = await part(bytes, 'xl/worksheets/sheet1.xml');
  assert.match(o, /<autoFilter ref="A2:C5"><filterColumn colId="2">/);
  assert.match(await part(bytes, 'xl/comments1.xml'), /<comment ref="B4" authorId="0">/);
  const vml = await part(bytes, 'xl/drawings/vmlDrawing1.vml');
  assert.match(vml, /<x:Anchor>\n {4}2, 15, 2, 10, 4, 15, 6, 4<\/x:Anchor>/);
  assert.match(vml, /<x:Row>3<\/x:Row><x:Column>1<\/x:Column>/);
  const table = await part(bytes, 'xl/tables/table1.xml');
  assert.match(table, /ref="E9:F11"><autoFilter ref="E9:F11"\/>/);
  assert.match(await part(bytes, 'xl/drawings/drawing1.xml'), /<xdr:from><xdr:col>4<\/xdr:col><xdr:colOff>0<\/xdr:colOff><xdr:row>13<\/xdr:row>.*<xdr:to><xdr:col>6<\/xdr:col><xdr:colOff>0<\/xdr:colOff><xdr:row>16<\/xdr:row>/s);
  assert.match(await part(bytes, 'xl/workbook.xml'), /hidden="1">O!\$A\$2:\$C\$5<\/definedName>/);
  assert.ok((await part(bytes, 'xl/worksheets/sheet2.xml')).includes('<f>SUM(O!E10:E11)+O!B4</f>'));
  assert.ok(table.includes('<calculatedColumnFormula>O!$A$3*2</calculatedColumnFormula>'), table);
  const { bytes: b2 } = await save(base, [ins('insertCols', 1, 1, 1)]);
  assert.match(await part(b2, 'xl/worksheets/sheet1.xml'), /<autoFilter ref="A1:D4"><filterColumn colId="3">/);
  assert.match(await part(b2, 'xl/comments1.xml'), /<comment ref="C3"/);
  assert.match(await part(b2, 'xl/drawings/vmlDrawing1.vml'), /3, 15, 1, 10, 5, 15, 5, 4<\/x:Anchor>.*<x:Row>2<\/x:Row><x:Column>2<\/x:Column>/s);
  assert.match(await part(b2, 'xl/tables/table1.xml'), /ref="F8:G10"><autoFilter ref="F8:G10"\/>/);
  assert.match(await part(b2, 'xl/drawings/drawing1.xml'), /<xdr:from><xdr:col>5<\/xdr:col>/);
});

test('structure blocks at save: a note on a deleted row, an op that crosses a table, threaded comments; a one-cell drawing anchor moves', async () => {
  const base = await objectsBook();
  await assert.rejects(S.buildXlsx(base, [ins('deleteRows', 1, 2, 1)]), isPatchError(/note/i));
  await assert.rejects(S.buildXlsx(base, [ins('insertRows', 1, 8, 1)]), isPatchError(/table/i));
  await assert.rejects(S.buildXlsx(base, [ins('deleteCols', 1, 5, 1)]), isPatchError(/table/i));
  const one = await S.buildXlsx(await objectsBook({ anchor: 'oneCellAnchor' }), [ins('insertRows', 1, 0, 1)]);
  assert.match(await part(one.bytes, 'xl/drawings/drawing1.xml'), /<xdr:from><xdr:col>4<\/xdr:col><xdr:colOff>0<\/xdr:colOff><xdr:row>13<\/xdr:row>/);
  await assert.rejects(S.buildXlsx(await objectsBook({ threaded: true }), [ins('insertRows', 1, 0, 1)]), isPatchError(/threaded|comment/i));
});

test('structure blocks at save: unknown position-carrying content, protection, lossy parts, data tables, array cuts, cells pushed off the sheet, uneven CF', async () => {
  const cases = [
    ['page breaks', { dTail: `${D_TAIL}`.replace('<ignoredErrors', '<rowBreaks count="1" manualBreakCount="1"><brk id="4" max="16383" man="1"/></rowBreaks><ignoredErrors') }, /page break/i],
    ['extLst', { dTail: `${D_TAIL}<extLst><ext uri="{78C0D931-6437-407d-A8EE-F0AAD7539E65}"/></extLst>` }, /extension|extLst/i],
    ['protected', { dTail: `<sheetProtection sheet="1" objects="1"/>${D_TAIL}` }, /protected/i],
    ['data table', { dRows: D_ROWS.replace('<f>C5*2</f>', '<f t="dataTable" ref="D5:D5" dt2D="0" dtr="0" r1="A1"/>') }, /data table/i],
    ['array cut', { dRows: D_ROWS.replace('<c r="C10"><v>10</v></c>', '<c r="C10"><f t="array" ref="C10:C12">A1:A3</f><v>1</v></c>') }, /array/i],
  ];
  for (const [label, o, re] of cases) {
    const base = await wBook(o);
    await assert.rejects(S.buildXlsx(base, [ins('insertRows', 1, label === 'array cut' ? 10 : 2, 1)]), isPatchError(re), label);
  }
  const chart = await withParts(await wBook(), { files: { 'xl/charts/chartEx1.xml': `${DECL}<c:chartSpace xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart"/>` } });
  for (const op of [ins('insertRows', 1, 2, 1), { kind: 'sheetRename', sheet: 1, name: 'Z' }, { kind: 'sort', sheet: 4, range: R(1, 0, 3, 1), byRow: new Int32Array([1, 2, 0]) }]) {
    await assert.rejects(S.buildXlsx(chart, [op]), isPatchError(/chart/i), op.kind);
  }
  const full = await wBook({ dRows: `${D_ROWS}<row r="1048576"><c r="A1048576"><v>1</v></c></row>` });
  await assert.rejects(S.buildXlsx(full, [ins('insertRows', 1, 2, 1)]), isPatchError(/end of the sheet/i));
  const uneven = await wBook({ dTail: D_TAIL.replace('<formula>C5&gt;$A$1</formula>', '<formula>C$5&gt;C6</formula>') });
  await assert.rejects(S.buildXlsx(uneven, [ins('insertRows', 1, 6, 1)]), isPatchError(/conditional format/i));
  const wbProtected = await makeXlsx({ sheets: [{ name: 'A', xml: sheetXml(ROWS3) }, { name: 'B', xml: sheetXml(ROWS3) }] });
  const zip = await JSZip.loadAsync(wbProtected);
  zip.file('xl/workbook.xml', (await zip.file('xl/workbook.xml').async('string')).replace('<bookViews>', '<workbookProtection lockStructure="1"/><bookViews>'));
  const locked = await zip.generateAsync({ type: 'nodebuffer' });
  for (const op of [{ kind: 'sheetRename', sheet: 1, name: 'Z' }, { kind: 'sheetDelete', sheet: 2 }, { kind: 'sheetDuplicate', sheet: 1, newSheet: 3, name: 'C', index: 2 }]) {
    await assert.rejects(S.buildXlsx(locked, [op]), isPatchError(/protected/i), op.kind);
  }
});

test('sheetRename: the name, app.xml titles, formulas on every sheet, names and CF / DV formulas get the new name (quoted when needed); strings and hyperlink locations do not', async () => {
  const fTail = '<dataValidations count="1"><dataValidation type="list" sqref="B1"><formula1>D!$A$1:$A$3</formula1></dataValidation></dataValidations>';
  const base = await wBook({ fTail });
  const { bytes } = await save(base, [{ kind: 'sheetRename', sheet: 1, name: 'My D' }]);
  assert.deepEqual(changedEntries(base, bytes), ['docProps/app.xml', 'xl/workbook.xml', 'xl/worksheets/sheet2.xml']);
  const f = await part(bytes, 'xl/worksheets/sheet2.xml');
  for (const text of ["<f>'My D'!C5</f>", "<f>SUM('My D'!C5:C10)</f>", "<f>'My D'!$C$10</f>", '<f>LEN("D!C5")</f>', "<formula1>'My D'!$A$1:$A$3</formula1>"]) assert.ok(f.includes(text), text);
  const wb = await part(bytes, 'xl/workbook.xml');
  assert.match(wb, /<sheet name="My D" sheetId="1" r:id="rId1"\/>/);
  assert.match(wb, /localSheetId="0">'My D'!\$A\$1:\$H\$12<\/definedName><definedName name="Abs">'My D'!\$C\$5:\$C\$10<\/definedName><definedName name="Rel">'My D'!C5<\/definedName>/);
  assert.match(await part(bytes, 'docProps/app.xml'), /<vt:lpstr>My D<\/vt:lpstr><vt:lpstr>F<\/vt:lpstr>/);
  assert.match(await part(bytes, 'xl/worksheets/sheet1.xml'), /location="F!A1"/);
  const { meta: m } = await meta(bytes);
  assert.equal(m.sheets[0].name, 'My D');
  const { bytes: b2 } = await save(base, [{ kind: 'sheetRename', sheet: 3, name: 'X' }]);
  assert.ok((await part(b2, 'xl/worksheets/sheet2.xml')).includes('<f>X!A1</f>'));
  for (const name of ['f', 'History', 'a/b', '', "'q", 'x'.repeat(32)]) {
    await assert.rejects(S.buildXlsx(base, [{ kind: 'sheetRename', sheet: 1, name }]), isPatchError(/sheet name/i), name);
  }
});

test('sheetDelete: the part and its own parts go, workbook / rels / content types / app.xml follow, local names are removed or renumbered; a sheet in use is refused', async () => {
  const names = `${W_NAMES}<definedName name="Loc" localSheetId="2">'My Data'!$A$1</definedName><definedName name="FLoc" localSheetId="1">F!$A$1</definedName>`;
  const base = await wBook({ names });
  const { bytes } = await save(base, [{ kind: 'sheetDelete', sheet: 2 }]);
  assert.deepEqual(changedEntries(base, bytes), ['-xl/worksheets/sheet2.xml', '[Content_Types].xml', 'docProps/app.xml', 'xl/_rels/workbook.xml.rels', 'xl/workbook.xml']);
  const wb = await part(bytes, 'xl/workbook.xml');
  assert.ok(!wb.includes('name="F"') && !wb.includes('FLoc'), wb);
  assert.match(wb, /<definedName name="Loc" localSheetId="1">'My Data'!\$A\$1<\/definedName>/);
  assert.ok(!(await part(bytes, '[Content_Types].xml')).includes('sheet2.xml'));
  assert.ok(!(await part(bytes, 'xl/_rels/workbook.xml.rels')).includes('sheet2.xml'));
  assert.match(await part(bytes, 'docProps/app.xml'), /<vt:i4>3<\/vt:i4>.*<vt:vector size="3" baseType="lpstr"><vt:lpstr>D<\/vt:lpstr><vt:lpstr>My Data<\/vt:lpstr><vt:lpstr>Srt<\/vt:lpstr>/s);
  // Deleting the active sheet activates the next one (activeTab, tabSelected), like Excel.
  const view = '<sheetViews><sheetView tabSelected="1" workbookViewId="0"/></sheetViews>';
  const act = await makeXlsx({ sheets: [{ name: 'A', xml: sheetXml(ROWS3, { head: view }) }, { name: 'B', xml: sheetXml(ROWS3, { head: view.replace(' tabSelected="1"', '') }) }, { name: 'C', xml: sheetXml(ROWS3) }], view: ' activeTab="0"' });
  const { bytes: ba } = await save(act, [{ kind: 'sheetDelete', sheet: 1 }]);
  assert.match(await part(ba, 'xl/workbook.xml'), /activeTab="0"/);
  assert.match(await part(ba, 'xl/worksheets/sheet2.xml'), /<sheetView tabSelected="1" workbookViewId="0"\/>/);
  const { meta: m } = await meta(bytes);
  assert.deepEqual(m.sheets.map((s) => s.name), ['D', 'My Data', 'Srt']);
  await assert.rejects(S.buildXlsx(base, [{ kind: 'sheetDelete', sheet: 1 }]), isPatchError(/F!A1/));
  await assert.rejects(S.buildXlsx(base, [{ kind: 'sheetDelete', sheet: 3 }]), isPatchError(/F!A3/));
  // 3D span and the last visible sheet.
  const span = await wBook({ fRows: '', names: "<definedName name=\"All\">SUM('D:My Data'!$A$1)</definedName>" });
  await assert.rejects(S.buildXlsx(span, [{ kind: 'sheetDelete', sheet: 2 }]), isPatchError(/3D/));
  const two = await makeXlsx({ sheets: [{ name: 'A', xml: sheetXml(ROWS3) }, { name: 'B', xml: sheetXml(ROWS3), state: 'hidden' }] });
  await assert.rejects(S.buildXlsx(two, [{ kind: 'sheetDelete', sheet: 1 }]), isPatchError(/visible/));
  // A sheet with notes, a drawing and a table: its own parts go with it.
  const objects = await objectsBook({ pRows: '<row r="1"><c r="A1"><v>1</v></c></row>' });
  const { bytes: b2 } = await save(objects, [{ kind: 'sheetDelete', sheet: 2 }]);
  assert.ok((await part(b2, 'xl/comments1.xml')) !== undefined, 'the other sheet keeps its parts');
  const { bytes: b3 } = await save(objects, [{ kind: 'sheetDelete', sheet: 1 }]);
  for (const gone of ['xl/worksheets/sheet1.xml', 'xl/worksheets/_rels/sheet1.xml.rels', 'xl/comments1.xml', 'xl/drawings/vmlDrawing1.vml', 'xl/drawings/drawing1.xml', 'xl/tables/table1.xml']) {
    assert.equal(await part(b3, gone), undefined, gone);
  }
  const ct = await part(b3, '[Content_Types].xml');
  assert.ok(!ct.includes('comments1') && !ct.includes('drawing1') && !ct.includes('table1'), ct);
  // A table used by a formula elsewhere keeps its sheet.
  const used = await objectsBook({ pRows: '<row r="1"><c r="A1"><f>SUM(T1[b])</f><v>6</v></c></row>' });
  await assert.rejects(S.buildXlsx(used, [{ kind: 'sheetDelete', sheet: 1 }]), isPatchError(/T1/));
});

test('sheetDuplicate: a copy of the part (no tab selection) at its index; refused with notes, drawings, tables, local names or references to the source sheet', async () => {
  const base = await wBook();
  const { bytes } = await save(base, [{ kind: 'sheetDuplicate', sheet: 3, newSheet: 9, name: 'Copy', index: 1 }]);
  assert.deepEqual(changedEntries(base, bytes), ['+xl/worksheets/sheet5.xml', '[Content_Types].xml', 'docProps/app.xml', 'xl/_rels/workbook.xml.rels', 'xl/workbook.xml']);
  assert.equal(await part(bytes, 'xl/worksheets/sheet5.xml'), await part(base, 'xl/worksheets/sheet3.xml'));
  const wb = await part(bytes, 'xl/workbook.xml');
  assert.match(wb, /<sheet name="D"[^>]*\/><sheet name="Copy" sheetId="9" r:id="rId\d+"\/><sheet name="F"/);
  assert.match(wb, /localSheetId="0">D!/);
  const { model, meta: m } = await meta(bytes);
  assert.deepEqual(m.sheets.map((s) => s.name), ['D', 'Copy', 'F', 'My Data', 'Srt']);
  assert.equal(model.getRows(1, 0, 1).rows[0].cells[0].v, 1);
  // tabSelected is not copied; plain formulas are.
  const sel = await makeXlsx({ sheets: [{ name: 'A', xml: sheetXml(ROWS3, { head: '<sheetViews><sheetView tabSelected="1" workbookViewId="0"/></sheetViews>' }) }] });
  const { bytes: b2 } = await save(sel, [{ kind: 'sheetDuplicate', sheet: 1, newSheet: 2, name: 'A (2)', index: 1 }]);
  const copy = await part(b2, 'xl/worksheets/sheet2.xml');
  assert.ok(!copy.includes('tabSelected') && copy.includes('<f>A2*2</f>'), copy);
  await assert.rejects(S.buildXlsx(base, [{ kind: 'sheetDuplicate', sheet: 1, newSheet: 9, name: 'D2', index: 1 }]), isPatchError(/name/i));
  await assert.rejects(S.buildXlsx(base, [{ kind: 'sheetDuplicate', sheet: 4, newSheet: 9, name: 'S2', index: 1 }]), isPatchError(/Srt!/));
  await assert.rejects(S.buildXlsx(await objectsBook(), [{ kind: 'sheetDuplicate', sheet: 1, newSheet: 9, name: 'O2', index: 1 }]), isPatchError(/duplicated/i));
  await assert.rejects(S.buildXlsx(base, [{ kind: 'sheetDuplicate', sheet: 3, newSheet: 2, name: 'Copy', index: 1 }]), isPatchError(/id/));
  await assert.rejects(S.buildXlsx(base, [{ kind: 'sheetDuplicate', sheet: 3, newSheet: 9, name: 'f', index: 1 }]), isPatchError(/sheet name/i));
});

test('sort: cells of the range move by row with their styles, formulas translate (references with a sheet prefix stay), hyperlinks follow; the rest of each row stays', async () => {
  const base = await wBook();
  const op = { kind: 'sort', sheet: 4, range: R(1, 0, 3, 1), byRow: new Int32Array([1, 2, 0]) };
  const { bytes } = await save(base, [op]);
  assert.deepEqual(changedEntries(base, bytes), ['xl/workbook.xml', 'xl/worksheets/sheet4.xml']);
  const x = await part(bytes, 'xl/worksheets/sheet4.xml');
  assert.ok(x.includes('<row r="2"><c r="A2"><v>1</v></c><c r="B2"><f>A2*10+Srt!$C$1</f><v>110</v></c><c r="C2"><v>200</v></c></row>'), x);
  assert.ok(x.includes('<row r="3"><c r="A3"><v>2</v></c><c r="B3"><f>A3*10</f><v>20</v></c><c r="C3"><v>300</v></c></row>'), x);
  assert.ok(x.includes('<row r="4"><c r="A4"><v>3</v></c><c r="B4"><f>A4*10</f><v>30</v></c><c r="C4"><v>400</v></c></row>'), x);
  assert.match(x, /<hyperlink ref="A2" location="D!A1"\/>/);
  // shared clones in the range are written out
  const shared = SRT_ROWS.replace('<f>A2*10</f>', '<f t="shared" ref="B2:B4" si="0">A2*10</f>').replace('<f>A3*10+Srt!$C$1</f>', '<f t="shared" si="0"/>').replace('<f>A4*10</f>', '<f t="shared" si="0"/>');
  const b2 = await makeXlsx({ sheets: [{ name: 'Srt', xml: sheetXml(shared) }] });
  const { bytes: s2 } = await save(b2, [{ ...op, sheet: 1 }]);
  const x2 = await part(s2, 'xl/worksheets/sheet1.xml');
  assert.ok(!x2.includes('t="shared"') && x2.includes('<c r="B2"><f>A2*10</f>') && x2.includes('<c r="B4"><f>A4*10</f>'), x2);
  // refused: a merge or an array in the range, a byRow that is not a permutation
  const merged = await makeXlsx({ sheets: [{ name: 'Srt', xml: sheetXml(SRT_ROWS, { tail: '<mergeCells count="1"><mergeCell ref="A3:B3"/></mergeCells>' }) }] });
  await assert.rejects(S.buildXlsx(merged, [{ ...op, sheet: 1 }]), isPatchError(/merge/i));
  const array = await makeXlsx({ sheets: [{ name: 'Srt', xml: sheetXml(SRT_ROWS.replace('<f>A4*10</f>', '<f t="array" ref="B4:B5">A4:A5</f>')) }] });
  await assert.rejects(S.buildXlsx(array, [{ ...op, sheet: 1 }]), isPatchError(/array/i));
  await assert.rejects(S.buildXlsx(base, [{ ...op, byRow: new Int32Array([0, 0, 1]) }]), isPatchError(/order/i));
});

test('a journal that mixes cell edits, merges, structure and sheet ops applies every op at its own positions', async () => {
  const base = await wBook();
  const ops = [
    { kind: 'cells', sheet: 1, cells: [[4, 2, { value: { t: 'n', v: 50 } }]] },
    { kind: 'merge', sheet: 1, range: R(19, 0, 19, 1) },
    ins('insertRows', 1, 0, 1),
    { kind: 'cells', sheet: 1, cells: [[0, 0, { value: { t: 'n', v: 7 } }]] },
    { kind: 'sheetRename', sheet: 1, name: 'DD' },
    ins('deleteCols', 1, 7, 1),
    { kind: 'sheetAdd', sheet: 10, name: 'New', index: 4 },
    { kind: 'sheetDuplicate', sheet: 10, newSheet: 11, name: 'New2', index: 5 },
    { kind: 'sheetDelete', sheet: 10 },
  ];
  const expect = [{ sheet: 1, r: 5, c: 2, value: { t: 'n', v: 50 } }, { sheet: 1, r: 0, c: 0, value: { t: 'n', v: 7 } }];
  const { bytes } = await save(base, ops, expect);
  assert.match(await part(bytes, 'xl/worksheets/sheet1.xml'), /<mergeCell ref="A21:B21"\/>/);
  assert.ok((await part(bytes, 'xl/worksheets/sheet2.xml')).includes('<f>DD!C6</f>'));
  const { meta: m } = await meta(bytes);
  assert.deepEqual(m.sheets.map((s) => s.name), ['DD', 'F', 'My Data', 'Srt', 'New2']);
});

test('V3s: a moved value, a rewritten formula, a name, a merge, a CF range, a hyperlink or a sheet name that is not what the ops give is caught (deep check off)', async () => {
  const base = await wBook();
  const ops = [ins('insertRows', 1, 2, 2)];
  const { bytes } = await save(base, ops);
  const d = await part(bytes, 'xl/worksheets/sheet1.xml');
  const f = await part(bytes, 'xl/worksheets/sheet2.xml');
  const wb = await part(bytes, 'xl/workbook.xml');
  const tampered = [
    ['xl/worksheets/sheet1.xml', d, '<c r="C12"><v>10</v></c>', '<c r="C12"><v>11</v></c>'],
    ['xl/worksheets/sheet1.xml', d, '<row r="12"><c r="C12"><v>10</v></c></row>', '<row r="12"><c r="C13"><v>10</v></c></row>'],
    ['xl/worksheets/sheet1.xml', d, 'C8+$A$1', 'C9+$A$1'],
    ['xl/worksheets/sheet1.xml', d, 'C13:D13', 'C14:D14'],
    ['xl/worksheets/sheet1.xml', d, '<f>C7*2</f>', '<f>C6*2</f>'],
    ['xl/worksheets/sheet2.xml', f, '<f>D!C7</f>', '<f>D!C8</f>'],
    ['xl/workbook.xml', wb, 'D!$C$7:$C$12', 'D!$C$7:$C$13'],
    ['xl/worksheets/sheet1.xml', d, 'sqref="C7:C12"><cfRule', 'sqref="C7:C13"><cfRule'],
    ['xl/worksheets/sheet1.xml', d, '<hyperlink ref="C12"', '<hyperlink ref="C11"'],
  ];
  for (const [name, text, from, to] of tampered) {
    assert.ok(text.includes(from), from);
    await assert.rejects(S.verifyXlsx(base, await tamper(bytes, { [name]: text.replace(from, to) }), ops, [], { deep: false }), isVerify('V3'), from);
  }
  const rn = [{ kind: 'sheetRename', sheet: 1, name: 'My D' }];
  const { bytes: b2 } = await save(base, rn);
  const wb2 = await part(b2, 'xl/workbook.xml');
  await assert.rejects(S.verifyXlsx(base, await tamper(b2, { 'xl/workbook.xml': wb2.replace('name="My D"', 'name="My E"') }), rn, [], { deep: false }), isVerify('V3'));
});

test('big file (non-lazy sheets, more than 10 MB): V3s catches a planted wrong formula without the deep check', async () => {
  const filler = (k) => {
    const rows = [];
    let size = 0;
    let seed = k * 7919;
    for (let r = 1; size < 2_600_000; r++) {
      seed = (seed * 48271) % 2147483647;
      const row = `<row r="${r}"><c r="A${r}"><v>${seed}</v></c><c r="B${r}"><v>${(seed * 31) % 1000003}</v></c></row>`;
      rows.push(row);
      size += row.length;
    }
    return rows.join('');
  };
  let refs = '';
  for (let r = 1; r <= 2000; r++) refs += `<row r="${r}"><c r="A${r}"><f>S1!A${r + 1}*2</f><v>0</v></c></row>`;
  const sheets = [filler(1), refs, filler(3), filler(4), filler(5), filler(6)];
  const made = await makeXlsx({ sheets: sheets.map((rows, i) => ({ name: `S${i + 1}`, xml: sheetXml(rows) })) });
  const src = await JSZip.loadAsync(made);
  const zip = new JSZip();
  for (const name of Object.keys(src.files)) if (!src.files[name].dir) zip.file(name, await src.file(name).async('nodebuffer'));
  const big = await zip.generateAsync({ type: 'nodebuffer', compression: 'STORE' });
  assert.ok(big.length > 10 << 20, `${big.length}`);
  const ops = [ins('insertRows', 1, 0, 1)];
  const { bytes } = await S.buildXlsx(big, ops);
  assert.ok(bytes.length > 10 << 20 && !S.deepVerifyAllowed(bytes), `${bytes.length}`);
  await S.verifyXlsx(big, bytes, ops, []);
  const s2 = await part(bytes, 'xl/worksheets/sheet2.xml');
  assert.ok(s2.includes('<c r="A1"><f>S1!A3*2</f>'), 'the formulas into S1 moved');
  const planted = await tamper(bytes, { 'xl/worksheets/sheet2.xml': s2.replace('<c r="A1"><f>S1!A3*2</f>', '<c r="A1"><f>S1!A2*2</f>') });
  assert.ok(!S.deepVerifyAllowed(planted));
  await assert.rejects(S.verifyXlsx(big, planted, ops, []), isVerify('V3'));
});

test('samples: insert / delete rows and columns, sort, rename, duplicate and delete sheets on styled.xlsx and the xlsx-save fixtures save, verify and reload, or are refused (PatchError)', async () => {
  const files = ['styled.xlsx', 'xlsx-save/objects.xlsx', 'xlsx-save/formulas.xlsx', 'xlsx-save/comments.xlsx', 'xlsx-save/formatting.xlsx'];
  let saved = 0;
  const refused = [];
  for (const file of files) {
    const base = fs.readFileSync(path.join(__dirname, '..', 'samples', file));
    const { meta: m0 } = await meta(base);
    const ids = m0.sheets.map((s) => Number(String(s.id).slice(1)));
    const id = ids[0];
    const candidates = [
      ins('insertRows', id, 0, 1), ins('insertRows', id, 3, 2), ins('deleteRows', id, 40, 3), ins('deleteRows', id, 1, 1),
      ins('insertCols', id, 0, 1), ins('insertCols', id, 2, 1), ins('deleteCols', id, 30, 2), ins('deleteCols', id, 1, 1),
      { kind: 'sort', sheet: id, range: R(1, 0, 3, 3), byRow: new Int32Array([2, 0, 1]) },
      { kind: 'sheetRename', sheet: id, name: 'Renamed sheet' },
      { kind: 'sheetDuplicate', sheet: ids[ids.length - 1], newSheet: Math.max(...ids) + 1, name: 'Dup', index: 0 },
    ];
    if (ids.length > 1) candidates.push({ kind: 'sheetDelete', sheet: ids[ids.length - 1] });
    for (const op of candidates) {
      let bytes;
      try {
        ({ bytes } = await S.buildXlsx(base, [op]));
      } catch (err) {
        assert.ok(err instanceof S.PatchError, `${file} ${op.kind}: ${err.stack}`);
        refused.push(`${file} ${op.kind}: ${err.message}`);
        continue;
      }
      await S.verifyXlsx(base, bytes, [op], [], { deep: true });
      await meta(bytes);
      saved++;
    }
  }
  // The fixtures are feature-rich: pivot tables, threaded comments and page breaks block structure (lossy / unknown
  // content), the rest are reference blocks. Every refusal must be one of these known blocks.
  const known = /pivot tables|threaded comments|page breaks|a note would be deleted|merged cells|array formula|#REF!|local defined names|very hidden/;
  assert.deepEqual(refused.filter((line) => !known.test(line)), [], refused.join('\n'));
  assert.ok(saved >= 20, `saved ${saved}, refused:\n${refused.join('\n')}`);
});

test('display == reload (S3 test 2 = S2 test 3): the edited model shows what the saved file shows after reload', async (t) => {
  if (typeof S.planEditForTest !== 'function') return t.skip('needs the S2b planners (planEditForTest)');
  const intents = (sid) => [
    { kind: 'insertRows', sheetId: sid, at: 2, count: 2 }, { kind: 'deleteCols', sheetId: sid, at: 5, count: 1 },
    { kind: 'insertCols', sheetId: sid, at: 0, count: 1 }, { kind: 'deleteRows', sheetId: sid, at: 10, count: 3 },
  ];
  let planned = 0;
  let compared = 0;
  for (const file of ['styled.xlsx', 'xlsx-save/formulas.xlsx', 'xlsx-save/formatting.xlsx']) {
    const base = fs.readFileSync(path.join(__dirname, '..', 'samples', file));
    const model = S.workbookToModel(await S.loadWorkbook(new Uint8Array(base)));
    // The S4 host sets these facts; structural plans fail closed without them.
    model.structureFacts = { lossy: [], positionContent: new Map(), filterColumns: new Map() };
    const sid = model.getMeta().sheets[0].id;
    const ops = [];
    for (const intent of intents(sid)) {
      const e = S.planEditForTest(model, intent);
      if (!e || !e.after) continue;
      S.applyEdit(model, e);
      ops.push(...e.after.ops);
      planned++;
    }
    if (!ops.length) continue;
    let bytes;
    try {
      ({ bytes } = await save(base, ops));
    } catch (e) {
      // Content the S4 host reports as position-carrying (page breaks, ...) is refused by the save: fail closed, nothing to compare.
      if (e instanceof S.PatchError && /cannot move it yet/.test(e.message)) continue;
      throw e;
    }
    const reloaded = S.workbookToModel(await S.loadWorkbook(new Uint8Array(bytes)));
    const strip = (rows) => rows.rows.map((r) => ({ r: r.r, cells: r.cells.map((c) => ({ c: c.c, v: c.v, t: c.t, f: c.f })) }));
    assert.deepEqual(strip(reloaded.getRows(0, 0, 60)), strip(model.getRows(0, 0, 60)), file);
    compared++;
  }
  if (!planned) return t.skip('the S2b structure planners are not there yet (every structural intent was refused)');
  assert.ok(compared > 0, 'no file was saved and compared');
});

// ===== S3b fix round 1 (review of p17-s3): regression tests written before the fixes =====

test('fix: sheetDuplicate is refused while a workbook-scope name refers to the source sheet (one sheet or a 3D span over it); V3s catches it too', async () => {
  const src = sheetXml('<row r="1"><c r="A1"><v>1</v></c><c r="B1"><f>SUM(SrcAll)</f><v>1</v></c></row>');
  const oth = sheetXml('<row r="1"><c r="A1"><v>2</v></c></row>');
  const book = (names) => makeXlsx({ sheets: [{ name: 'Src', xml: src }, { name: 'Oth', xml: oth }, { name: 'Last', xml: oth }], names });
  const dup = [{ kind: 'sheetDuplicate', sheet: 1, newSheet: 9, name: 'Src (2)', index: 1 }];
  await assert.rejects(S.buildXlsx(await book('<definedName name="SrcAll">Src!$A$1:$A$10</definedName>'), dup), isPatchError(/SrcAll/));
  await assert.rejects(S.buildXlsx(await book("<definedName name=\"Q\">'Src'!$A$1+1</definedName>"), dup), isPatchError(/"Q"/));
  // A 3D span Src:Last has Oth as a middle member: Excel copies the name to the copy of Oth too.
  const dupOth = [{ kind: 'sheetDuplicate', sheet: 2, newSheet: 9, name: 'Oth (2)', index: 2 }];
  await assert.rejects(S.buildXlsx(await book('<definedName name="ThreeD">Src:Last!$A$1</definedName>'), dupOth), isPatchError(/ThreeD/));
  // A name on another sheet: the copy reads it like Excel's copy does; it saves.
  const okBase = await book('<definedName name="SrcAll">Oth!$A$1:$A$10</definedName>');
  const { bytes } = await save(okBase, dup);
  // V3s: the same output checked against a base where the name refers to the source sheet.
  const wb0 = await part(okBase, 'xl/workbook.xml');
  const wb1 = await part(bytes, 'xl/workbook.xml');
  const badBase = await tamper(okBase, { 'xl/workbook.xml': wb0.replace('Oth!$A$1:$A$10', 'Src!$A$1:$A$10') });
  const badBytes = await tamper(bytes, { 'xl/workbook.xml': wb1.replace('Oth!$A$1:$A$10', 'Src!$A$1:$A$10') });
  await assert.rejects(S.verifyXlsx(badBase, badBytes, dup, [], { deep: false }), isVerify('V3', /SrcAll/));
});

test('fix: sort is refused when a hidden row would move (hidden or zero-height rows); a sort that keeps hidden rows in place saves', async () => {
  const rows = '<row r="1"><c r="A1"><v>3</v></c></row><row r="2" hidden="1"><c r="A2"><v>1</v></c></row>' +
    '<row r="3"><c r="A3"><v>2</v></c></row><row r="4"><c r="A4"><v>0</v></c></row>';
  const base = await makeXlsx({ sheets: [{ name: 'S', xml: sheetXml(rows) }] });
  const op = (by) => [{ kind: 'sort', sheet: 1, range: R(0, 0, 3, 0), byRow: new Int32Array(by) }];
  await assert.rejects(S.buildXlsx(base, op([1, 2, 0, 3])), isPatchError(/hidden/i)); // the hidden row's value goes to row 1
  await assert.rejects(S.buildXlsx(base, op([3, 2, 0, 1])), isPatchError(/hidden/i)); // a visible value goes into row 2
  const { bytes } = await save(base, op([3, 1, 2, 0]));
  assert.match(await part(bytes, 'xl/worksheets/sheet1.xml'), /<row r="1"><c r="A1"><v>0<\/v><\/c><\/row><row r="2" hidden="1"><c r="A2"><v>1<\/v><\/c><\/row>/);
  const zero = await makeXlsx({ sheets: [{ name: 'S', xml: sheetXml(rows.replace(' hidden="1"', ''), { head: '<sheetFormatPr defaultRowHeight="15" zeroHeight="1"/>' }) }] });
  await assert.rejects(S.buildXlsx(zero, op([3, 1, 2, 0])), isPatchError(/hidden/i));
});

test('fix: another sheet with a data consolidation or an unknown extension that names the changed sheet blocks insert / delete rows, rename and delete', async () => {
  const plain = '<row r="1"><c r="A1"><v>1</v></c></row>';
  const cons = (sheet) => `<dataConsolidate><dataRefs count="1"><dataRef ref="A1:A6" sheet="${sheet}"/></dataRefs></dataConsolidate>`;
  const ext = (text) => `<extLst><ext uri="{XYZ}" xmlns:q="urn:q"><q:foo>${text}</q:foo></ext></extLst>`;
  const ops = [ins('insertRows', 1, 1, 1), ins('deleteRows', 1, 1, 1), { kind: 'sheetRename', sheet: 1, name: 'DD' }, { kind: 'sheetDelete', sheet: 1 }];
  for (const [label, fTail, re] of [['none', '', null], ['consolidation', cons('D'), /consolidat/i], ['extension', ext('D!A5'), /extension/i],
    ['other consolidation', cons('My Data'), null], ['other extension', ext('nothing'), null]]) {
    const base = await wBook({ fRows: plain, fTail, names: '' });
    for (const op of ops) {
      if (re) await assert.rejects(S.buildXlsx(base, [op]), isPatchError(re), `${label} ${op.kind}`);
      else await save(base, [op]);
    }
  }
});

test('fix: structural saves check row attributes, <cols>, page setup and drawing anchors of every sheet (a tamper is caught)', async () => {
  const base = await wBook({ dRows: D_ROWS.replace('<row r="10">', '<row r="10" hidden="1">') });
  const ops = [ins('insertRows', 1, 2, 2)];
  const { bytes } = await save(base, ops);
  const d = await part(bytes, 'xl/worksheets/sheet1.xml');
  const f = await part(bytes, 'xl/worksheets/sheet2.xml');
  const m = await part(bytes, 'xl/worksheets/sheet3.xml');
  const tampered = [
    ['xl/worksheets/sheet1.xml', d, '<row r="12" hidden="1">', '<row r="12">'],
    ['xl/worksheets/sheet1.xml', d, 'ht="20"', 'ht="2"'],
    ['xl/worksheets/sheet1.xml', d, 'width="12"', 'width="2"'],
    ['xl/worksheets/sheet1.xml', d, MARGINS, ''],
    ['xl/worksheets/sheet2.xml', f, '<row r="1">', '<row r="1" ht="30" customHeight="1">'],
    ['xl/worksheets/sheet2.xml', f, '<sheetData>', '<cols><col min="1" max="1" width="2" customWidth="1"/></cols><sheetData>'],
    ['xl/worksheets/sheet3.xml', m, '<row r="1">', '<row r="1" hidden="1">'],
    ['xl/worksheets/sheet3.xml', m, '</sheetData>', `</sheetData>${MARGINS}`],
  ];
  for (const [name, text, from, to] of tampered) {
    assert.ok(text.includes(from), from);
    const bad = await tamper(bytes, { [name]: text.replace(from, to) });
    for (const deep of [false, true]) {
      await assert.rejects(S.verifyXlsx(base, bad, ops, [], { deep }), (err) => err instanceof S.SaveVerifyError && /V1|V3/.test(err.step), `${name}: ${from}`);
    }
  }
  const ob = await objectsBook();
  const oops = [ins('insertRows', 1, 0, 1)];
  const { bytes: b2 } = await save(ob, oops);
  const dr = await part(b2, 'xl/drawings/drawing1.xml');
  assert.ok(dr.includes('<xdr:row>13</xdr:row>'));
  const bad = await tamper(b2, { 'xl/drawings/drawing1.xml': dr.replace('<xdr:row>13</xdr:row>', '<xdr:row>12</xdr:row>') });
  await assert.rejects(S.verifyXlsx(ob, bad, oops, [], { deep: true }), isVerify('V3', /drawing/i));
});
