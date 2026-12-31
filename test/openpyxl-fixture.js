// Workbooks in the form other programs write: openpyxl (drawings and charts without a prefix, relationships with absolute
// targets, notes in xl/comments/comment1.xml) and the Open XML SDK (<x:worksheet>). Written by hand: openpyxl is not needed.
const JSZip = require('jszip');

const MAIN = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main';
const REL = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
const A = 'http://schemas.openxmlformats.org/drawingml/2006/main';
const PNG = 'iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mP8z8DwHwAFBQIAX8jx0gAAAABJRU5ErkJggg==';
const CT = 'application/vnd.openxmlformats-officedocument.';

const end = (tag, c, r) => `<${tag}><col>${c}</col><colOff>0</colOff><row>${r}</row><rowOff>0</rowOff></${tag}>`;
const EXT = '<ext cx="1905000" cy="952500"/>';
/** An anchor around `body`; the top left corner is in row `r`. */
const ANCHORS = {
  oneCell: (r, body) => `<oneCellAnchor>${end('from', 4, r)}${EXT}${body}<clientData/></oneCellAnchor>`,
  twoCell: (r, body) => `<twoCellAnchor>${end('from', 4, r)}${end('to', 8, r + 6)}${body}<clientData/></twoCellAnchor>`,
  absolute: (r, body) => `<absoluteAnchor><pos x="2438400" y="${r * 190500}"/>${EXT}${body}<clientData/></absoluteAnchor>`,
};
const picture = (id, rid) =>
  `<pic><nvPicPr><cNvPr id="${id}" name="Image ${id}" descr="Picture"/><cNvPicPr/></nvPicPr><blipFill><a:blip r:embed="${rid}" cstate="print"/><a:stretch><a:fillRect/></a:stretch></blipFill>` +
  '<spPr><a:prstGeom prst="rect"/></spPr></pic>';
const frame = (id, rid) =>
  `<graphicFrame><nvGraphicFramePr><cNvPr id="${id}" name="Chart ${id}"/><cNvGraphicFramePr/></nvGraphicFramePr><xfrm/><a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/chart">` +
  `<c:chart xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart" r:id="${rid}"/></a:graphicData></a:graphic></graphicFrame>`;
const ser = (i, col) =>
  `<ser><idx val="${i}"/><order val="${i}"/><tx><strRef><f>'Data'!${col}1</f></strRef></tx><spPr><a:ln xmlns:a="${A}"><a:prstDash val="solid"/></a:ln></spPr>` +
  `<cat><numRef><f>'Data'!$A$2:$A$4</f></numRef></cat><val><numRef><f>'Data'!$${col}$2:$${col}$4</f></numRef></val></ser>`;
const CHART =
  `<chartSpace xmlns="http://schemas.openxmlformats.org/drawingml/2006/chart"><chart><plotArea><barChart><barDir val="col"/><grouping val="clustered"/>${ser(0, 'B')}${ser(1, 'C')}` +
  '<gapWidth val="150"/><axId val="10"/><axId val="100"/></barChart><catAx><axId val="10"/><scaling><orientation val="minMax"/></scaling><axPos val="l"/><majorTickMark val="none"/><minorTickMark val="none"/><crossAx val="100"/><lblOffset val="100"/></catAx>' +
  '<valAx><axId val="100"/><scaling><orientation val="minMax"/></scaling><axPos val="l"/><majorGridlines/><majorTickMark val="none"/><minorTickMark val="none"/><crossAx val="10"/></valAx></plotArea>' +
  '<legend><legendPos val="r"/></legend><plotVisOnly val="1"/><dispBlanksAs val="gap"/></chart></chartSpace>';
const VML =
  '<xml xmlns:o="urn:schemas-microsoft-com:office:office" xmlns:v="urn:schemas-microsoft-com:vml" xmlns:x="urn:schemas-microsoft-com:office:excel"><o:shapelayout v:ext="edit"><o:idmap v:ext="edit" data="1"/></o:shapelayout>' +
  '<v:shapetype id="_x0000_t202" coordsize="21600,21600" o:spt="202" path="m,l,21600r21600,l21600,xe"><v:stroke joinstyle="miter"/><v:path gradientshapeok="t" o:connecttype="rect"/></v:shapetype>' +
  '<v:shape id="_x0000_s0001" type="#_x0000_t202" style="position:absolute; margin-left:59.25pt;margin-top:1.5pt;width:144px;height:79px;z-index:1;visibility:hidden" fillcolor="#ffffe1" o:insetmode="auto"><v:fill color2="#ffffe1"/><v:shadow color="black" obscured="t"/>' +
  '<v:path o:connecttype="none"/><v:textbox style="mso-direction-alt:auto"><div style="text-align:left"/></v:textbox><x:ClientData ObjectType="Note"><x:MoveWithCells/><x:SizeWithCells/><x:AutoFill>False</x:AutoFill><x:Row>1</x:Row><x:Column>1</x:Column></x:ClientData></v:shape></xml>';

const rels = (list) => `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">${list.map(([id, type, target]) => `<Relationship Type="${REL}/${type}" Target="${target}" Id="${id}"/>`).join('')}</Relationships>`;

/**
 * A workbook as openpyxl saves it: sheet "Data" with months and two columns of numbers.
 * @param {{ objects?: ['picture' | 'chart', 'oneCell' | 'twoCell' | 'absolute'][], table?: boolean, note?: string, edit?: Record<string, (xml: string) => string> }} o
 * `edit`: changes of parts, by name.
 */
async function openpyxlBook({ objects = [], table = false, note, edit = {} } = {}) {
  const parts = {};
  const types = [];
  const sheetRels = [];
  let tail = '';
  if (objects.length) {
    const links = [];
    const items = objects.map(([kind, anchor], i) => {
      const rid = `rId${i + 1}`;
      const target = kind === 'chart' ? `/xl/charts/chart${i + 1}.xml` : `/xl/media/image${i + 1}.png`;
      links.push([rid, kind === 'chart' ? 'chart' : 'image', target]);
      parts[target.slice(1)] = kind === 'chart' ? CHART : Buffer.from(PNG, 'base64');
      if (kind === 'chart') types.push([target, `${CT}drawingml.chart+xml`]);
      return ANCHORS[anchor](1 + i * 8, (kind === 'chart' ? frame : picture)(i + 1, rid));
    });
    parts['xl/drawings/drawing1.xml'] = `<wsDr xmlns="http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing" xmlns:a="${A}" xmlns:r="${REL}">${items.join('')}</wsDr>`;
    parts['xl/drawings/_rels/drawing1.xml.rels'] = rels(links);
    types.push(['/xl/drawings/drawing1.xml', `${CT}drawing+xml`]);
    sheetRels.push(['rId1', 'drawing', '/xl/drawings/drawing1.xml']);
    tail += `<drawing xmlns:r="${REL}" r:id="rId1"/>`;
  }
  if (note) {
    parts['xl/comments/comment1.xml'] = `<comments xmlns="${MAIN}"><authors><author>Ann</author></authors><commentList><comment ref="B2" authorId="0" shapeId="0"><text><t>${note}</t></text></comment></commentList></comments>`;
    parts['xl/drawings/commentsDrawing1.vml'] = VML;
    types.push(['/xl/comments/comment1.xml', `${CT}spreadsheetml.comments+xml`]);
    sheetRels.push(['comments', 'comments', '/xl/comments/comment1.xml'], ['anysvml', 'vmlDrawing', '/xl/drawings/commentsDrawing1.vml']);
    tail += `<legacyDrawing xmlns:r="${REL}" r:id="anysvml"/>`;
  }
  if (table) {
    parts['xl/tables/table1.xml'] = `<table xmlns="${MAIN}" id="1" name="Months" displayName="Months" ref="A1:C4" headerRowCount="1"><autoFilter ref="A1:C4"/><tableColumns count="3"><tableColumn id="1" name="Month"/><tableColumn id="2" name="North"/><tableColumn id="3" name="South"/></tableColumns></table>`;
    types.push(['/xl/tables/table1.xml', `${CT}spreadsheetml.table+xml`]);
    sheetRels.push(['rId9', 'table', '/xl/tables/table1.xml']);
    tail += `<tableParts count="1"><tablePart xmlns:r="${REL}" r:id="rId9"/></tableParts>`;
  }
  const row = (r, name, ...n) => `<row r="${r}"><c r="A${r}" t="s"><v>${name}</v></c>${n.map((v, i) => `<c r="${'BC'[i]}${r}"${r === 1 ? ' t="s"' : r === 2 ? ' s="1"' : ''}><v>${v}</v></c>`).join('')}</row>`;
  parts['xl/worksheets/sheet1.xml'] =
    `<worksheet xmlns="${MAIN}"><sheetPr><outlinePr summaryBelow="1" summaryRight="1"/><pageSetUpPr/></sheetPr><dimension ref="A1:C4"/><sheetViews><sheetView workbookViewId="0"><selection activeCell="A1" sqref="A1"/></sheetView></sheetViews>` +
    `<sheetFormatPr baseColWidth="8" defaultRowHeight="15"/><cols><col width="20" customWidth="1" min="1" max="1"/></cols><sheetData>${row(1, 0, 1, 2)}${row(2, 3, 10, 20)}${row(3, 4, 11, 21)}${row(4, 5, 12, 22)}</sheetData>` +
    `<pageMargins left="0.75" right="0.75" top="1" bottom="1" header="0.5" footer="0.5"/>${tail}</worksheet>`;
  if (sheetRels.length) parts['xl/worksheets/_rels/sheet1.xml.rels'] = rels(sheetRels);
  parts['xl/sharedStrings.xml'] = `<sst xmlns="${MAIN}" uniqueCount="6">${['Month', 'North', 'South', 'Jan', 'Feb', 'Mar'].map((t) => `<si><t>${t}</t></si>`).join('')}</sst>`;
  const font = '<name val="Calibri"/><family val="2"/>';
  parts['xl/styles.xml'] =
    `<styleSheet xmlns="${MAIN}"><numFmts count="0"/><fonts count="2"><font>${font}<color theme="1"/><sz val="11"/><scheme val="minor"/></font><font>${font}<b val="1"/><color rgb="00FF0000"/><sz val="11"/></font></fonts>` +
    '<fills count="2"><fill><patternFill/></fill><fill><patternFill patternType="gray125"/></fill></fills><borders count="1"><border><left/><right/><top/><bottom/><diagonal/></border></borders><cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs>' +
    '<cellXfs count="2"><xf numFmtId="0" fontId="0" fillId="0" borderId="0" pivotButton="0" quotePrefix="0" xfId="0"/><xf numFmtId="2" fontId="1" fillId="0" borderId="0" applyNumberFormat="1" applyFont="1" pivotButton="0" quotePrefix="0" xfId="0"/></cellXfs><cellStyles count="1"><cellStyle name="Normal" xfId="0" builtinId="0" hidden="0"/></cellStyles></styleSheet>';
  parts['xl/workbook.xml'] = `<workbook xmlns="${MAIN}"><workbookPr/><bookViews><workbookView activeTab="0"/></bookViews><sheets><sheet xmlns:r="${REL}" name="Data" sheetId="1" state="visible" r:id="rId1"/></sheets><definedNames/><calcPr calcId="124519" fullCalcOnLoad="1"/></workbook>`;
  parts['xl/_rels/workbook.xml.rels'] = rels([['rId1', 'worksheet', '/xl/worksheets/sheet1.xml'], ['rId2', 'sharedStrings', 'sharedStrings.xml'], ['rId3', 'styles', 'styles.xml']]);
  parts['_rels/.rels'] = rels([['rId1', 'officeDocument', 'xl/workbook.xml'], ['rId3', 'extended-properties', 'docProps/app.xml']]);
  parts['docProps/app.xml'] = '<Properties xmlns="http://schemas.openxmlformats.org/officeDocument/2006/extended-properties"><Application>Microsoft Excel</Application><AppVersion>3.1</AppVersion></Properties>';
  types.push(['/xl/worksheets/sheet1.xml', `${CT}spreadsheetml.worksheet+xml`], ['/xl/sharedStrings.xml', `${CT}spreadsheetml.sharedStrings+xml`], ['/xl/styles.xml', `${CT}spreadsheetml.styles+xml`], ['/xl/workbook.xml', `${CT}spreadsheetml.sheet.main+xml`], ['/docProps/app.xml', `${CT}extended-properties+xml`]);
  parts['[Content_Types].xml'] =
    '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/>' +
    `<Default Extension="png" ContentType="image/png"/><Default Extension="vml" ContentType="${CT}vmlDrawing"/>${types.map(([name, type]) => `<Override PartName="${name}" ContentType="${type}"/>`).join('')}</Types>`;
  const zip = new JSZip();
  for (const [name, data] of Object.entries(parts)) {
    if (edit[name] && edit[name](data) === data) throw new Error(`${name}: the edit changes nothing`);
    zip.file(name, edit[name] ? edit[name](data) : data);
  }
  for (const name of Object.keys(edit)) if (!parts[name]) throw new Error(`no part ${name}`);
  return zip.generateAsync({ type: 'uint8array', compression: 'DEFLATE' });
}

/** A part whose default namespace gets the prefix `p` (as the Open XML SDK writes it with 'x'). */
const withPrefix = (p) => (xml) => xml.replace(/(<\/?)(?=[A-Za-z][\w.-]*[\s/>])/g, `$1${p}:`).replace(' xmlns="', ` xmlns:${p}="`);
/** A part with another name for the prefix `from`. */
const renamed = (from, to) => (xml) => xml.replace(new RegExp(`(<\\/?|\\s)${from}:|(\\sxmlns:)${from}(?==)`, 'g'), (_, tag, decl) => (decl ? decl + to : `${tag}${to}:`));

module.exports = { openpyxlBook, withPrefix, renamed };
