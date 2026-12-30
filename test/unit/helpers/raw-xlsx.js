// A small .xlsx from the XML of its rows, so a test controls every <c>, <f> and <v> (also what ExcelJS cannot write).
'use strict';
const JSZip = require('jszip');

const NS = 'xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"';
const XML = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n';
const REL = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
const esc = (s) => String(s).replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;').replace(/"/g, '&quot;');

function at(addr) {
  const m = /^([A-Z]+)(\d+)$/.exec(addr);
  let c = 0;
  for (const ch of m[1]) c = c * 26 + ch.charCodeAt(0) - 64;
  return { r: Number(m[2]) - 1, c: c - 1 };
}

/** A value or [formula, stored result (undefined = none), attributes of <f>, attributes of <c>] -> the <c> element. */
function cellXml(addr, v) {
  const [f, x, fAttrs = '', cAttrs = ''] = Array.isArray(v) ? v : [undefined, v];
  const fx = f === undefined ? '' : f === '' ? `<f${fAttrs}/>` : `<f${fAttrs}>${esc(f)}</f>`;
  if (x === undefined || x === null) return `<c r="${addr}"${cAttrs}>${fx}</c>`;
  if (typeof x === 'number') return `<c r="${addr}"${cAttrs}>${fx}<v>${x}</v></c>`;
  if (typeof x === 'boolean') return `<c r="${addr}"${cAttrs} t="b">${fx}<v>${x ? 1 : 0}</v></c>`;
  if (x.e) return `<c r="${addr}"${cAttrs} t="e">${fx}<v>${x.e}</v></c>`;
  if (f !== undefined) return `<c r="${addr}"${cAttrs} t="str">${fx}<v>${esc(x)}</v></c>`;
  return `<c r="${addr}"${cAttrs} t="inlineStr"><is><t xml:space="preserve">${esc(x)}</t></is></c>`;
}

/** Cells by address ({A1: value | [formula, result, <f> attributes, <c> attributes]}) -> the rows. `rowAttrs`: by row number. */
function rowsXml(cells, rowAttrs = {}) {
  const rows = new Map();
  for (const [addr, v] of Object.entries(cells)) {
    const { r, c } = at(addr);
    if (!rows.has(r)) rows.set(r, []);
    rows.get(r).push([c, cellXml(addr, v)]);
  }
  return [...rows].sort((a, b) => a[0] - b[0]).map(([r, list]) => `<row r="${r + 1}"${rowAttrs[r + 1] ?? ''}>${list.sort((a, b) => a[0] - b[0]).map((x) => x[1]).join('')}</row>`).join('');
}

/**
 * sheets: {name: cells | {cells, rowAttrs, tail (XML after sheetData), rels: [type, target, external?][]}}.
 * o: names (XML of <definedName>s), calcPr (its attributes), files ({path: XML}), types (XML of <Override>s).
 * Cell formats: s="1" = a date, s="2" = a date with time, s="3" = 0.00.
 */
async function rawXlsx(sheets, o = {}) {
  const zip = new JSZip();
  const list = Object.entries(sheets).map(([name, s]) => ({ name, ...(s.cells ? s : { cells: s }) }));
  zip.file(
    '[Content_Types].xml',
    `${XML}<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/><Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/>${list.map((_, i) => `<Override PartName="/xl/worksheets/sheet${i + 1}.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>`).join('')}${o.types ?? ''}</Types>`,
  );
  zip.file('_rels/.rels', `${XML}<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="${REL}/officeDocument" Target="xl/workbook.xml"/></Relationships>`);
  zip.file(
    'xl/workbook.xml',
    `${XML}<workbook ${NS}><sheets>${list.map((s, i) => `<sheet name="${esc(s.name)}" sheetId="${i + 1}" r:id="rId${i + 1}"/>`).join('')}</sheets>${o.names ? `<definedNames>${o.names}</definedNames>` : ''}<calcPr calcId="191029"${o.calcPr ? ` ${o.calcPr}` : ''}/></workbook>`,
  );
  zip.file(
    'xl/_rels/workbook.xml.rels',
    `${XML}<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">${list.map((_, i) => `<Relationship Id="rId${i + 1}" Type="${REL}/worksheet" Target="worksheets/sheet${i + 1}.xml"/>`).join('')}<Relationship Id="rId${list.length + 1}" Type="${REL}/styles" Target="styles.xml"/>${o.workbookRels ?? ''}</Relationships>`,
  );
  zip.file(
    'xl/styles.xml',
    `${XML}<styleSheet ${NS}><fonts count="1"><font><sz val="11"/><name val="Calibri"/></font></fonts><fills count="2"><fill><patternFill patternType="none"/></fill><fill><patternFill patternType="gray125"/></fill></fills><borders count="1"><border><left/><right/><top/><bottom/><diagonal/></border></borders><cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs><cellXfs count="4"><xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/><xf numFmtId="14" fontId="0" fillId="0" borderId="0" xfId="0" applyNumberFormat="1"/><xf numFmtId="22" fontId="0" fillId="0" borderId="0" xfId="0" applyNumberFormat="1"/><xf numFmtId="2" fontId="0" fillId="0" borderId="0" xfId="0" applyNumberFormat="1"/></cellXfs><cellStyles count="1"><cellStyle name="Normal" xfId="0" builtinId="0"/></cellStyles></styleSheet>`,
  );
  list.forEach((s, i) => {
    zip.file(`xl/worksheets/sheet${i + 1}.xml`, `${XML}<worksheet ${NS}><sheetData>${typeof s.cells === 'string' ? s.cells : rowsXml(s.cells, s.rowAttrs)}</sheetData>${s.tail ?? ''}</worksheet>`);
    if (s.rels) zip.file(`xl/worksheets/_rels/sheet${i + 1}.xml.rels`, `${XML}<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">${s.rels.map(([type, target, external], k) => `<Relationship Id="rId${k + 1}" Type="${REL}/${type}" Target="${esc(target)}"${external ? ' TargetMode="External"' : ''}/>`).join('')}</Relationships>`);
  });
  for (const [name, xml] of Object.entries(o.files ?? {})) zip.file(name, xml);
  return zip.generateAsync({ type: 'nodebuffer', compression: 'DEFLATE' });
}

module.exports = { rawXlsx, cellXml, rowsXml, at, XML, NS, REL };
