// (0.2.5) Conditional formats and lists of values in a REAL VS Code: real keys and mouse in the grid -> the host -> the
// cells are painted again -> undo -> Save leaves the rules, the lists and the formulas in the file as they were.
'use strict';
const assert = require('node:assert/strict');
const fs = require('node:fs');
const ExcelJS = require('exceljs');
const JSZip = require('jszip');
const vscode = require('vscode');
const h = require('./helpers');
const { gridDriver } = require('./webview-driver');

const PART = 'xl/worksheets/sheet1.xml';
const RULES =
  '<conditionalFormatting sqref="A1:A4"><cfRule type="cellIs" dxfId="0" priority="1" operator="equal"><formula>$C$1</formula></cfRule></conditionalFormatting>' +
  '<conditionalFormatting sqref="B1:B4"><cfRule type="dataBar" priority="2"><dataBar><cfvo type="min"/><cfvo type="max"/><color rgb="FF638EC6"/></dataBar></cfRule></conditionalFormatting>' +
  '<conditionalFormatting sqref="E1:E4"><cfRule type="expression" dxfId="0" priority="3"><formula>$B1&gt;$D$1/3</formula></cfRule></conditionalFormatting>' +
  '<dataValidations count="1"><dataValidation type="list" allowBlank="1" sqref="C1"><formula1>"open,closed"</formula1></dataValidation></dataValidations>';

/** A: a status, B: numbers with bars, C1: a list whose value picks the painted rows, D1: a formula, E: a rule that uses its result. */
async function bookBytes() {
  const wb = new ExcelJS.Workbook();
  const ws = wb.addWorksheet('Data');
  ['open', 'closed', 'open', 'closed'].forEach((v, i) => (ws.getRow(i + 1).values = [v, (i + 1) * 10]));
  ws.getCell('C1').value = 'open';
  ws.getCell('D1').value = { formula: 'SUM(B1:B4)', result: 100 };
  for (let r = 1; r <= 4; r++) ws.getCell(`E${r}`).value = 'e';
  const zip = await JSZip.loadAsync(await wb.xlsx.writeBuffer());
  zip.file(PART, (await zip.file(PART).async('string')).replace('<pageMargins', `${RULES}<pageMargins`));
  const styles = await zip.file('xl/styles.xml').async('string');
  zip.file('xl/styles.xml', styles.replace(/<dxfs[^>]*\/>|<dxfs.*?<\/dxfs>/, '<dxfs count="1"><dxf><fill><patternFill><bgColor rgb="FFFFFF00"/></patternFill></fill></dxf></dxfs>'));
  return zip.generateAsync({ type: 'nodebuffer' });
}

suite('xlsx conditional formats and lists (0.2.5)', () => {
  let api;
  suiteSetup(async () => {
    const ext = h.extension();
    api = ext.isActive ? ext.exports : await ext.activate();
    await h.closeAll();
  });
  teardown(() => h.closeAll());

  test('painted on opening; a value chosen from the list paints other rows; undo; Save keeps rules, list and formula', async () => {
    const name = 'it-cf.xlsx';
    h.writeBytes(name, await bookBytes());
    const uri = h.fileUri(name);
    const key = uri.toString();
    const state = () => {
      try {
        return api.state(key);
      } catch {
        return undefined;
      }
    };
    await h.openWith(name);
    await h.waitFor(() => state()?.viewReady && state().editState, { timeout: 30_000, message: 'the editor' });
    await vscode.commands.executeCommand('notifications.clearAll');
    const t = await gridDriver();
    await t.need('cell', 'A', 1);
    /** The rows of a column that are yellow now. */
    const yellow = (col) =>
      t.eval((col) => {
        const cells = [...document.querySelectorAll('.fv-c')].filter((e) => e.offsetParent && getComputedStyle(e).backgroundColor === 'rgb(255, 255, 0)');
        return [1, 2, 3, 4].filter((r) => cells.some((e) => {
          const [b, want] = [e.getBoundingClientRect(), window.__t.cell(col, r)];
          return Math.abs(b.bottom - want.b) < 3 && Math.abs(b.right - want.r) < 3;
        })).join();
      }, col);
    const becomes = (rows, col = 'A') => h.waitFor(async () => (await yellow(col)) === rows, { message: `yellow rows ${rows}` }).catch(async (e) => assert.equal(await yellow(col), rows, e.message));
    await becomes('1,3');
    await becomes('4', 'E');
    assert.equal(await t.eval(() => [...document.querySelectorAll('.fv-databar')].filter((e) => e.offsetParent).length), 4);

    await t.cell('C', 1);
    await t.press('Alt+ArrowDown');
    await h.waitFor(async () => (await t.labels('.fv-list [role=option]')).join() === 'open,closed', { message: 'the list' });
    if (process.env.FS_CF_SHOT) await t.screenshot(process.env.FS_CF_SHOT);
    await t.press('ArrowDown');
    await t.press('Enter');
    await becomes('2,4');
    await t.press('Control+z');
    await becomes('1,3');
    await t.click('.fv-list-btn');
    await t.click('.fv-list [role=option]', 'closed');
    await becomes('2,4');

    await t.cell('B', 1);
    await t.type('200');
    await t.press('Enter');
    await becomes('1', 'E'); // D1 is calculated again: 290
    await t.press('Control+z');
    await becomes('4', 'E');

    await t.press('Control+s');
    await h.waitFor(() => state().dirty === false && !h.isDirty(uri), { message: 'the save' });
    const xml = await (await JSZip.loadAsync(fs.readFileSync(uri.fsPath))).file(PART).async('string');
    assert.match(xml, /<formula>\$C\$1<\/formula>/);
    assert.match(xml, /<formula>\$B1&gt;\$D\$1\/3<\/formula>/);
    assert.match(xml, /<formula1>"open,closed"<\/formula1>/);
    assert.match(xml, /<f>SUM\(B1:B4\)<\/f>/);
    assert.deepEqual(await t.eval(() => window.__csp), []);
  });
});
