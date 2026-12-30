// Word documents for the edit tests (test/unit/docx-edit.test.js): built in memory with every kind of content the editor
// must keep: fields, content controls, tracked changes, comments, bookmarks, sections, merged and nested tables, …
const JSZip = require('jszip');

const W = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
const R = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
const A = 'http://schemas.openxmlformats.org/drawingml/2006';
const HEAD = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\r\n';
const NS = `xmlns:w="${W}" xmlns:r="${R}" xmlns:wp="${A}/wordprocessingDrawing" xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006" xmlns:m="http://schemas.openxmlformats.org/officeDocument/2006/math" xmlns:v="urn:schemas-microsoft-com:vml" xmlns:o="urn:schemas-microsoft-com:office:office" xmlns:w14="http://schemas.microsoft.com/office/word/2010/wordml" xmlns:wps="http://schemas.microsoft.com/office/word/2010/wordprocessingShape" mc:Ignorable="w14"`;
const PNG = Buffer.from('iVBORw0KGgoAAAANSUhEUgAAAAoAAAAFCAIAAADzBuo/AAAAEElEQVR4nGP4z8CABxGQBgBGzQT8OYjTdQAAAABJRU5ErkJggg==', 'base64');

const t = (text, pr = '') => `<w:r>${pr && `<w:rPr>${pr}</w:rPr>`}<w:t xml:space="preserve">${text}</w:t></w:r>`;
const p = (inner, pPr = '') => `<w:p>${pPr && `<w:pPr>${pPr}</w:pPr>`}${inner}</w:p>`;
const li = (text, id, lvl = 0) => p(t(text), `<w:numPr><w:ilvl w:val="${lvl}"/><w:numId w:val="${id}"/></w:numPr>`);
const cell = (inner, tcPr = '') => `<w:tc><w:tcPr><w:tcW w:w="2000" w:type="dxa"/>${tcPr}</w:tcPr>${inner}</w:tc>`;
const table = (rows, cols) => `<w:tbl><w:tblPr><w:tblStyle w:val="TableGrid"/><w:tblW w:w="0" w:type="auto"/></w:tblPr><w:tblGrid>${'<w:gridCol w:w="2000"/>'.repeat(cols)}</w:tblGrid>${rows.map((r) => `<w:tr>${r}</w:tr>`).join('')}</w:tbl>`;
const field = (instr, shown) => `<w:r><w:fldChar w:fldCharType="begin"/></w:r><w:r><w:instrText xml:space="preserve"> ${instr} </w:instrText></w:r><w:r><w:fldChar w:fldCharType="separate"/></w:r>${shown}<w:r><w:fldChar w:fldCharType="end"/></w:r>`;
const picture = (id) =>
  `<w:r><w:drawing><wp:inline distT="0" distB="0" distL="0" distR="0"><wp:extent cx="952500" cy="476250"/><wp:docPr id="${id}" name="Picture ${id}" descr="A small picture"/><a:graphic xmlns:a="${A}/main"><a:graphicData uri="${A}/picture"><pic:pic xmlns:pic="${A}/picture"><pic:nvPicPr><pic:cNvPr id="${id}" name="a.png"/><pic:cNvPicPr/></pic:nvPicPr><pic:blipFill><a:blip r:embed="rIdPic"/><a:stretch><a:fillRect/></a:stretch></pic:blipFill><pic:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="952500" cy="476250"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></pic:spPr></pic:pic></a:graphicData></a:graphic></wp:inline></w:drawing></w:r>`;
const textBox =
  `<w:r><mc:AlternateContent><mc:Choice Requires="wps"><w:drawing><wp:inline><wp:extent cx="1800000" cy="600000"/><wp:docPr id="90" name="Text Box 90"/><a:graphic xmlns:a="${A}/main"><a:graphicData uri="http://schemas.microsoft.com/office/word/2010/wordprocessingShape"><wps:wsp><wps:cNvSpPr txBox="1"/><wps:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="1800000" cy="600000"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></wps:spPr><wps:txbx><w:txbxContent>${p(t('Text in a box'))}</w:txbxContent></wps:txbx><wps:bodyPr/></wps:wsp></a:graphicData></a:graphic></wp:inline></w:drawing></mc:Choice><mc:Fallback><w:pict><v:rect style="width:100pt;height:40pt"><v:textbox><w:txbxContent>${p(t('Text in a box'))}</w:txbxContent></v:textbox></v:rect></w:pict></mc:Fallback></mc:AlternateContent></w:r>`;
const ID = 'w:author="Ann" w:date="2026-01-02T03:04:05Z"';

const STYLES = `${HEAD}<w:styles xmlns:w="${W}"><w:docDefaults><w:rPrDefault><w:rPr><w:rFonts w:ascii="Calibri" w:hAnsi="Calibri"/><w:sz w:val="22"/></w:rPr></w:rPrDefault><w:pPrDefault><w:pPr><w:spacing w:after="160" w:line="259" w:lineRule="auto"/></w:pPr></w:pPrDefault></w:docDefaults>
<w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/><w:qFormat/></w:style>
<w:style w:type="paragraph" w:styleId="berschrift1"><w:name w:val="heading 1"/><w:basedOn w:val="Normal"/><w:next w:val="Normal"/><w:pPr><w:keepNext/><w:outlineLvl w:val="0"/></w:pPr><w:rPr><w:b/><w:color w:val="2F5496"/><w:sz w:val="32"/></w:rPr></w:style>
<w:style w:type="character" w:default="1" w:styleId="DefaultParagraphFont"><w:name w:val="Default Paragraph Font"/><w:semiHidden/></w:style>
<w:style w:type="character" w:styleId="Strong"><w:name w:val="Strong"/><w:rPr><w:b/></w:rPr></w:style>
<w:style w:type="table" w:default="1" w:styleId="TableNormal"><w:name w:val="Normal Table"/><w:tblPr><w:tblInd w:w="0" w:type="dxa"/><w:tblCellMar><w:left w:w="108" w:type="dxa"/><w:right w:w="108" w:type="dxa"/></w:tblCellMar></w:tblPr></w:style>
<w:style w:type="table" w:styleId="TableGrid"><w:name w:val="Table Grid"/><w:basedOn w:val="TableNormal"/><w:tblPr><w:tblBorders><w:top w:val="single" w:sz="4" w:space="0" w:color="auto"/><w:left w:val="single" w:sz="4" w:space="0" w:color="auto"/><w:bottom w:val="single" w:sz="4" w:space="0" w:color="auto"/><w:right w:val="single" w:sz="4" w:space="0" w:color="auto"/><w:insideH w:val="single" w:sz="4" w:space="0" w:color="auto"/><w:insideV w:val="single" w:sz="4" w:space="0" w:color="auto"/></w:tblBorders></w:tblPr></w:style>
</w:styles>`;
const level = (i, fmt, text) => `<w:lvl w:ilvl="${i}"><w:start w:val="1"/><w:numFmt w:val="${fmt}"/><w:lvlText w:val="${text}"/><w:lvlJc w:val="left"/><w:pPr><w:ind w:left="${720 * (i + 1)}" w:hanging="360"/></w:pPr></w:lvl>`;
const NUMBERING = `${HEAD}<w:numbering xmlns:w="${W}"><w:abstractNum w:abstractNumId="3"><w:multiLevelType w:val="multilevel"/>${level(0, 'decimal', '%1.')}${level(1, 'decimal', '%1.%2')}${level(2, 'lowerRoman', '(%3)')}</w:abstractNum><w:num w:numId="1"><w:abstractNumId w:val="3"/></w:num><w:num w:numId="2"><w:abstractNumId w:val="3"/><w:lvlOverride w:ilvl="0"><w:startOverride w:val="5"/></w:lvlOverride></w:num></w:numbering>`;

/** The body of the "everything" document. */
const BODY = [
  p(`<w:bookmarkStart w:id="0" w:name="_Toc1"/>${t('First ')}${t('heading')}<w:bookmarkEnd w:id="0"/>`, '<w:pStyle w:val="berschrift1"/>'),
  p(`${t('Plain text with ')}${t('bold', '<w:b/>')}${t(' and ')}${t('red 14pt', '<w:color w:val="FF0000"/><w:sz w:val="28"/>')}${t(' words.')}`),
  p(`${t('A ')}<w:hyperlink r:id="rIdLink">${t('link', '<w:u w:val="single"/>')}</w:hyperlink>${t(', a page ')}${field('PAGE', t('3'))}${t(', a note')}<w:r><w:rPr><w:vertAlign w:val="superscript"/></w:rPr><w:footnoteReference w:id="2"/></w:r>${t('.')}`),
  p(`${t('A ')}<w:commentRangeStart w:id="7"/>${t('commented')}<w:commentRangeEnd w:id="7"/><w:r><w:commentReference w:id="7"/></w:r>${t(' word, control ')}<w:sdt><w:sdtPr><w:id w:val="55"/></w:sdtPr><w:sdtContent>${t('inside')}</w:sdtContent></w:sdt>${t(' and x')}<m:oMath><m:r><m:t>a=b</m:t></m:r></m:oMath>`),
  p(`${t('Tracked: ')}<w:ins w:id="11" ${ID}>${t('new')}</w:ins>${t(' and ')}<w:del w:id="12" ${ID}><w:r><w:delText xml:space="preserve">old </w:delText></w:r></w:del>${t('text')}<w:r><w:rPr><w:b/><w:rPrChange w:id="13" ${ID}><w:rPr/></w:rPrChange></w:rPr><w:t>shiny</w:t></w:r>`),
  p(`<w:r><w:t>one</w:t><w:tab/><w:t>two</w:t><w:br/><w:t>three</w:t><w:noBreakHyphen/><w:t>four</w:t></w:r><w:proofErr w:type="spellStart"/>${t('mispeled')}<w:proofErr w:type="spellEnd"/><w:r><w:sym w:font="Wingdings" w:char="F0FC"/></w:r>`),
  li('Item one', 1), li('Item one a', 1, 1), li('Item two', 1), li('Five', 2), li('', 1),
  p(''),
  '<w:p/>',
  table([
    cell(p(t('A1')), '<w:vMerge w:val="restart"/>') + cell(p(t('B1')) + p(t('B1 second'))) + cell(p(t('C1'))),
    cell(p(''), '<w:vMerge/>') + cell(p(t('B2 wide')), '<w:gridSpan w:val="2"/>'),
    cell(p(t('A3'))) + cell(table([cell(p(t('inner')))], 1) + p('')) + cell(p(t('C3', '<w:b/>'))),
  ], 3),
  p(`${t('Picture: ')}${picture(1)}${t(' and box ')}${textBox}`),
  p(field('TOC \\o', '').replace('<w:r><w:fldChar w:fldCharType="end"/></w:r>', t('Contents line 1'))),
  p(t('Contents line 2')),
  p('<w:r><w:fldChar w:fldCharType="end"/></w:r>'),
  p(t('End of section one.'), '<w:sectPr><w:headerReference w:type="default" r:id="rIdHead"/><w:pgSz w:w="11906" w:h="16838"/><w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440" w:header="708" w:footer="708" w:gutter="0"/></w:sectPr>'),
  `<w:sdt><w:sdtPr><w:id w:val="56"/></w:sdtPr><w:sdtContent>${p(t('In a block control'))}</w:sdtContent></w:sdt>`,
  '<w:bookmarkStart w:id="1" w:name="between"/>',
  p(t('Hebrew \u05e9\u05dc\u05d5\u05dd and emoji \ud83c\udf89 end'), '<w:bidi/><w:jc w:val="right"/>'),
  '<w:bookmarkEnd w:id="1"/>',
  '\r\n  ',
  `<w:p w14:paraId="1A2B3C4D" w14:textId="77777777">\r\n    <w:r>\r\n      <w:t>Pretty printed</w:t>\r\n    </w:r>\r\n  </w:p>`,
  p(`<w:smartTag w:uri="urn:x" w:element="place">${t('Paris')}</w:smartTag>${t(' last  words &amp; &lt;more&gt;')}`),
].join('');

/** Builds a package. `o`: other body / parts ({ name: text }). */
async function makeDocx(o = {}) {
  const zip = new JSZip();
  const date = new Date(Date.UTC(2026, 0, 2));
  const add = (name, data) => zip.file(name, data, { date, createFolders: false });
  add('[Content_Types].xml', `${HEAD}<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Default Extension="png" ContentType="image/png"/><Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/>${o.bare ? '' : ['styles', 'numbering', 'footnotes', 'comments', 'settings'].map((n) => `<Override PartName="/word/${n}.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.${n}+xml"/>`).join('') + '<Override PartName="/word/header1.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.header+xml"/>'}</Types>`);
  add('_rels/.rels', `${HEAD}<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="${R}/officeDocument" Target="word/document.xml"/></Relationships>`);
  add('word/document.xml', `${HEAD}<w:document ${NS}><w:body>${o.body ?? BODY}${o.sect ?? '<w:sectPr><w:pgSz w:w="11906" w:h="16838"/><w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440" w:header="708" w:footer="708" w:gutter="0"/></w:sectPr>'}</w:body></w:document>`);
  if (!o.bare) {
    add('word/_rels/document.xml.rels', `${HEAD}<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">${['styles', 'numbering', 'footnotes', 'comments', 'settings'].map((n, i) => `<Relationship Id="rId${i + 1}" Type="${R}/${n}" Target="${n}.xml"/>`).join('')}<Relationship Id="rIdHead" Type="${R}/header" Target="header1.xml"/><Relationship Id="rIdPic" Type="${R}/image" Target="media/image1.png"/><Relationship Id="rIdLink" Type="${R}/hyperlink" Target="https://example.com/a?b=1&amp;c=2" TargetMode="External"/></Relationships>`);
    add('word/styles.xml', STYLES);
    add('word/numbering.xml', NUMBERING);
    const note = (id, type, inner) => `<w:footnote ${type && `w:type="${type}" `}w:id="${id}"><w:p><w:r>${inner}</w:r></w:p></w:footnote>`;
    add('word/footnotes.xml', `${HEAD}<w:footnotes ${NS}>${note(0, 'separator', '<w:separator/>')}${note(1, 'continuationSeparator', '<w:continuationSeparator/>')}${note(2, '', '<w:t>The note.</w:t>')}</w:footnotes>`);
    add('word/comments.xml', `${HEAD}<w:comments ${NS}><w:comment w:id="7" ${ID} w:initials="A">${p(t('Please check'))}</w:comment></w:comments>`);
    add('word/settings.xml', `${HEAD}<w:settings ${NS}>${o.settings ?? ''}<w:footnotePr><w:footnote w:id="0"/><w:footnote w:id="1"/></w:footnotePr><w:compat><w:compatSetting w:name="compatibilityMode" w:uri="http://schemas.microsoft.com/office/word" w:val="15"/></w:compat></w:settings>`);
    add('word/header1.xml', `${HEAD}<w:hdr ${NS}>${p(`${t('Header, page ')}${field('PAGE', t('1'))}`)}</w:hdr>`);
    add('word/media/image1.png', PNG);
  }
  for (const [name, data] of Object.entries(o.parts ?? {})) add(name, data);
  return new Uint8Array(await zip.generateAsync({ type: 'uint8array', compression: 'DEFLATE' }));
}

module.exports = { makeDocx, PNG, p, t, li, cell, table, field, HEAD, NS };
