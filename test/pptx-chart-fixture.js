// sample.pptx with the workbooks PowerPoint puts behind its charts (slide 6: columns and a pie).
const fs = require('node:fs');
const path = require('node:path');
const ExcelJS = require('exceljs');
const JSZip = require('jszip');

const CHARTS = {
  1: { names: ['2023', '2024'], rows: [['Q1', 120, 132], ['Q2', 135, 148], ['Q3', 128, 141], ['Q4', 150, 167]] },
  2: { names: ['Share of sessions'], rows: [['Desktop', 46], ['Mobile', 38], ['Tablet', 12], ['Other', 4]] },
};

/** @param {{ table?: boolean, book?: (sheet, workbook, number) => void, zip?: (zip) => Promise<void> }} o */
async function chartDeck(o = {}) {
  const zip = await JSZip.loadAsync(fs.readFileSync(path.join(__dirname, 'samples', 'sample.pptx')));
  for (const [n, { names, rows }] of Object.entries(CHARTS)) {
    const workbook = new ExcelJS.Workbook();
    const sheet = workbook.addWorksheet('Sheet1');
    if (o.table) sheet.addTable({ name: 'Table1', ref: 'A1', headerRow: true, columns: [{ name: 'Column1' }, ...names.map((name) => ({ name }))], rows });
    else sheet.addRows([[' ', ...names], ...rows]);
    o.book?.(sheet, workbook, Number(n));
    zip.file(`ppt/embeddings/Microsoft_Excel_Sheet${n}.xlsx`, Buffer.from(await workbook.xlsx.writeBuffer()));
    zip.file(`ppt/charts/_rels/chart${n}.xml.rels`, `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\r\n<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/package" Target="../embeddings/Microsoft_Excel_Sheet${n}.xlsx"/></Relationships>`);
    const xml = await zip.file(`ppt/charts/chart${n}.xml`).async('string');
    zip.file(`ppt/charts/chart${n}.xml`, xml.replace('</c:chartSpace>', '<c:externalData r:id="rId1"><c:autoUpdate val="0"/></c:externalData></c:chartSpace>'));
  }
  const types = await zip.file('[Content_Types].xml').async('string');
  zip.file('[Content_Types].xml', types.replace('<Default ', '<Default Extension="xlsx" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"/><Default '));
  await o.zip?.(zip);
  return zip.generateAsync({ type: 'uint8array', compression: 'DEFLATE' });
}

/** The cells of the workbook behind a chart, read by another program (ExcelJS). */
async function chartBook(bytes, n = 1) {
  const zip = await JSZip.loadAsync(bytes);
  const workbook = new ExcelJS.Workbook();
  await workbook.xlsx.load(await zip.file(`ppt/embeddings/Microsoft_Excel_Sheet${n}.xlsx`).async('nodebuffer'));
  const sheet = workbook.getWorksheet('Sheet1');
  const cells = [];
  sheet.eachRow({ includeEmpty: true }, (row, r) => (cells[r - 1] = Array.from({ length: Math.max(0, row.cellCount) }, (_, c) => row.getCell(c + 1).value)));
  return { cells, sheet };
}

module.exports = { chartDeck, chartBook };
