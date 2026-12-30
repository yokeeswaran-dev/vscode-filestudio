// PDF files for the edit tests, built in memory: forms, notes, links, bookmarks, nested page tree, in several file layouts.
'use strict';
const zlib = require('node:zlib');

const latin1 = (s) => Buffer.from(s, 'latin1');
const esc = (t) => t.replace(/[\\()]/g, (c) => `\\${c}`);

/**
 * Writes numbered objects as a PDF file. `objs[n]` is the text of object n + 1, or { dict, data } for a stream.
 * @param {(string | { dict: string, data: Buffer })[]} objs
 * @param {{ layout?: 'table' | 'stream', eol?: string, before?: string, after?: string, trailer?: string, version?: string }} [opts]
 */
function write(objs, opts = {}) {
  const { layout = 'table', eol = '\n', before = '', after = '', trailer = '', version = '1.7' } = opts;
  const parts = [latin1(before + `%PDF-${version}${eol}%\xe2\xe3\xcf\xd3${eol}`)];
  const base = latin1(before).length;
  let size = parts[0].length;
  const push = (b) => { parts.push(b); size += b.length; };
  const body = (o) => (typeof o === 'string' ? latin1(o) : Buffer.concat([latin1(`<< ${o.dict} /Length ${o.data.length} >>${eol}stream${eol === '\r' ? '\r\n' : eol}`), o.data, latin1(`${eol}endstream`)]));
  /** @type {[number, number, number][]} */
  const rows = [[0, 0, layout === 'table' ? 65535 : 0]];
  const packed = [];
  objs.forEach((o, i) => {
    if (layout === 'stream' && typeof o === 'string') {
      packed.push(i);
      return;
    }
    rows[i + 1] = [1, size - base, 0];
    push(Buffer.concat([latin1(`${i + 1} 0 obj${eol}`), body(o), latin1(`${eol}endobj${eol}`)]));
  });
  let last = objs.length;
  if (packed.length) {
    const num = ++last;
    let text = '';
    const head = packed.map((i) => { const at = Buffer.byteLength(text, 'latin1'); text += `${objs[i]}\n`; return `${i + 1} ${at}`; }).join(' ') + ' ';
    packed.forEach((i, k) => { rows[i + 1] = [2, num, k]; });
    const data = zlib.deflateSync(latin1(head + text));
    rows[num] = [1, size - base, 0];
    push(Buffer.concat([latin1(`${num} 0 obj${eol}`), body({ dict: `/Type /ObjStm /N ${packed.length} /First ${head.length} /Filter /FlateDecode`, data }), latin1(`${eol}endobj${eol}`)]));
  }
  const start = size - base;
  if (layout === 'stream') {
    const num = ++last;
    rows[num] = [1, start, 0];
    const raw = Buffer.alloc(rows.length * 7);
    rows.forEach(([t, a, b], i) => { raw[i * 7] = t; raw.writeUInt32BE(a, i * 7 + 1); raw.writeUInt16BE(b, i * 7 + 5); });
    // PNG "Up" predictor, as Word and Acrobat write it.
    const pred = Buffer.alloc(rows.length * 8);
    for (let r = 0; r < rows.length; r++) {
      pred[r * 8] = 2;
      for (let c = 0; c < 7; c++) pred[r * 8 + 1 + c] = (raw[r * 7 + c] - (r ? raw[(r - 1) * 7 + c] : 0)) & 255;
    }
    push(Buffer.concat([latin1(`${num} 0 obj${eol}`), body({ dict: `/Type /XRef /Size ${num + 1} /W [1 4 2] /Root 1 0 R ${trailer} /Filter /FlateDecode /DecodeParms << /Predictor 12 /Columns 7 >>`, data: zlib.deflateSync(pred) }), latin1(`${eol}endobj${eol}`)]));
  } else {
    push(latin1(`xref${eol}0 ${rows.length}${eol}${rows.map(([t, a, g]) => `${String(a).padStart(10, '0')} ${String(g).padStart(5, '0')} ${t ? 'n' : 'f'}${eol.length === 2 ? eol : ` ${eol}`}`).join('')}trailer${eol}<< /Size ${rows.length} /Root 1 0 R ${trailer} >>${eol}`));
  }
  push(latin1(`startxref${eol}${start}${eol}%%EOF${after}`));
  return Buffer.concat(parts);
}

/**
 * A document with everything an edit must keep: `pages` pages in a two-level page tree (size, rotation and resources
 * inherited), bookmarks, a named destination, links, a sticky note with its popup, a highlight, and a form.
 */
function rich(opts = {}) {
  const pages = Math.max(3, opts.pages ?? 5);
  /** @type {(string | { dict: string, data: Buffer })[]} */
  const objs = [];
  const add = (o) => objs.push(o);
  const FIX = 40; // objects with a fixed number come first
  for (let i = 0; i < FIX; i++) add('null');
  const set = (n, o) => { objs[n - 1] = o; };
  const pageNum = (i) => FIX + 1 + i * 2;
  const half = Math.ceil(pages / 2);
  const kids = (a, b) => { const out = []; for (let i = a; i < b; i++) out.push(`${pageNum(i)} 0 R`); return out.join(' '); };
  set(1, `<< /Type /Catalog /Pages 2 0 R /Outlines 5 0 R /AcroForm 10 0 R /Names << /Dests 8 0 R >> /PageLabels << /Nums [0 << /S /r >> 2 << /S /D >>] >> /Lang (en) >>`);
  set(2, `<< /Type /Pages /Kids [3 0 R 4 0 R] /Count ${pages} /MediaBox [0 0 612 792] /Resources << /Font << /F1 9 0 R >> >> >>`);
  set(3, `<< /Type /Pages /Parent 2 0 R /Kids [${kids(0, half)}] /Count ${half} >>`);
  set(4, `<< /Type /Pages /Parent 2 0 R /Kids [${kids(half, pages)}] /Count ${pages - half} /Rotate 90 >>`);
  set(5, '<< /Type /Outlines /First 6 0 R /Last 7 0 R /Count 2 >>');
  set(6, `<< /Title (First part) /Parent 5 0 R /Next 7 0 R /Dest [${pageNum(0)} 0 R /Fit] >>`);
  set(7, `<< /Title (Last part) /Parent 5 0 R /Prev 6 0 R /Dest (last) >>`);
  set(8, `<< /Names [(last) [${pageNum(pages - 1)} 0 R /XYZ 0 700 0]] >>`);
  set(9, '<< /Type /Font /Subtype /Type1 /BaseFont /Helvetica /Encoding /WinAnsiEncoding >>');
  set(10, '<< /Fields [11 0 R 12 0 R 13 0 R 16 0 R 17 0 R 21 0 R 22 0 R] /DA (/Helv 0 Tf 0 g) /DR << /Font << /Helv 9 0 R /ZaDb 18 0 R >> >> >>');
  const P1 = `${pageNum(0)} 0 R`;
  const widget = (name, rect, more) => `<< /Type /Annot /Subtype /Widget /T (${name}) /Rect [${rect}] /P ${P1} /F 4 ${more} >>`;
  set(11, widget('name', '72 600 272 620', '/FT /Tx /V (old name) /DA (/Helv 11 Tf 0 0 1 rg) /MaxLen 40 /MK << /BC [0 0 0] /BG [1 1 0.9] >>'));
  set(12, widget('address', '72 520 272 590', '/FT /Tx /Ff 4096 /DA (/Helv 10 Tf 0 g)'));
  set(13, widget('agree', '72 490 86 504', '/FT /Btn /V /Off /AS /Off /MK << /CA (4) >> /AP << /N << /Yes 19 0 R /Off 20 0 R >> >>'));
  const radio = (n, on, x) => set(n, `<< /Type /Annot /Subtype /Widget /Parent 16 0 R /Rect [${x} 460 ${x + 14} 474] /P ${P1} /F 4 /AS /${on === 'a' ? 'a' : 'Off'} /AP << /N << /${on} 19 0 R /Off 20 0 R >> >> >>`);
  radio(14, 'a', 72);
  radio(15, 'b', 100);
  set(16, '<< /FT /Btn /Ff 49152 /T (choice) /V /a /Kids [14 0 R 15 0 R] >>');
  set(17, widget('country', '72 420 222 440', '/FT /Ch /Ff 131072 /Opt [[(in) (India)] [(fr) (France)] [(jp) (Japan)]] /V (in) /DA (/Helv 0 Tf 0 g)'));
  set(18, '<< /Type /Font /Subtype /Type1 /BaseFont /ZapfDingbats >>');
  const form = (content, bbox = '0 0 14 14') => ({ dict: `/Type /XObject /Subtype /Form /BBox [${bbox}] /Resources << /Font << /ZaDb 18 0 R >> >>`, data: latin1(content) });
  set(19, form('q BT /ZaDb 12 Tf 2 3 Td (4) Tj ET Q'));
  set(20, form(''));
  set(21, widget('langs', '300 420 420 500', '/FT /Ch /Ff 2097152 /Opt [(Tamil) (English) (French) (Hindi)] /V [(Tamil)] /I [0] /DA (/Helv 10 Tf 0 g)'));
  set(22, widget('locked', '300 600 420 620', '/FT /Tx /Ff 1 /V (read only) /DA (/Helv 10 Tf 0 g)'));
  set(23, `<< /Type /Annot /Subtype /Link /Rect [72 300 200 320] /Border [0 0 0] /A << /S /URI /URI (https://example.com/) >> >>`);
  set(24, `<< /Type /Annot /Subtype /Link /Rect [72 270 200 290] /Border [0 0 0] /Dest [${pageNum(1)} 0 R /Fit] >>`);
  set(25, '<< /Type /Annot /Subtype /Text /Rect [500 700 520 720] /Contents (An old note) /T (Asha) /Name /Note /C [1 1 0] /F 28 /Popup 26 0 R /NM (old-note) /M (D:20260101120000Z) >>');
  set(26, '<< /Type /Annot /Subtype /Popup /Rect [400 600 500 700] /Parent 25 0 R /Open false >>');
  set(27, '<< /Type /Annot /Subtype /Highlight /Rect [72 716 160 736] /QuadPoints [72 736 160 736 72 716 160 716] /C [1 0.8 0] /CA 0.5 /F 4 /Contents () /T (Asha) >>');
  set(28, '[23 0 R 24 0 R 25 0 R 26 0 R 27 0 R]'); // page 2 keeps its annotations in an object of their own
  for (let i = 0; i < pages; i++) {
    const text = `BT /F1 18 Tf 1 0 0 1 72 ${i === 2 ? 200 : 720} Tm (${esc(`Page ${i + 1} needle`)}) Tj 1 0 0 1 72 ${i === 2 ? 170 : 690} Tm (some (more) text) Tj ET`.replace('(some (more)', '(some \\(more\\)');
    const annots = i === 0 ? '/Annots [11 0 R 12 0 R 13 0 R 14 0 R 15 0 R 17 0 R 21 0 R 22 0 R 23 0 R]' : i === 1 ? '/Annots 28 0 R' : '';
    add(`<< /Type /Page /Parent ${i < half ? 3 : 4} 0 R /Contents ${pageNum(i) + 1} 0 R ${annots} ${i === 2 ? '/MediaBox [0 0 400 300]' : ''} >>`);
    add(opts.layout === 'stream' ? { dict: '/Filter /FlateDecode', data: zlib.deflateSync(latin1(text)) } : { dict: '', data: latin1(text) });
  }
  return write(objs, { trailer: '/ID [<00112233445566778899aabbccddeeff> <00112233445566778899aabbccddeeff>]', ...opts });
}

/** A one-page file without page resources, annotations or form. */
const plain = (opts = {}) =>
  write(['<< /Type /Catalog /Pages 2 0 R >>', '<< /Type /Pages /Kids [3 0 R] /Count 1 >>', `<< /Type /Page /Parent 2 0 R /MediaBox [${opts.box ?? '0 0 300 400'}] ${opts.page ?? ''} >>`], opts);

// The letter table of Acrobat's own form font: names only what is not in StandardEncoding.
const ACROBAT_NAMES = '24 /breve /caron /circumflex /dotaccent /hungarumlaut /ogonek /ring /tilde 39 /quotesingle 96 /grave 128 /bullet /dagger /daggerdbl /ellipsis /emdash /endash /florin /fraction /guilsinglleft /guilsinglright /minus /perthousand /quotedblbase /quotedblleft /quotedblright /quoteleft /quoteright /quotesinglbase /trademark /fi /fl /Lslash /OE /Scaron /Ydieresis /Zcaron /dotlessi /lslash /oe /scaron /zcaron 160 /Euro 164 /currency 166 /brokenbar 168 /dieresis /copyright /ordfeminine 172 /logicalnot /.notdef /registered /macron /degree /plusminus /twosuperior /threesuperior /acute /mu 183 /periodcentered /cedilla /onesuperior /ordmasculine 188 /onequarter /onehalf /threequarters 192 /Agrave /Aacute /Acircumflex /Atilde /Adieresis /Aring /AE /Ccedilla /Egrave /Eacute /Ecircumflex /Edieresis /Igrave /Iacute /Icircumflex /Idieresis /Eth /Ntilde /Ograve /Oacute /Ocircumflex /Otilde /Odieresis /multiply /Oslash /Ugrave /Uacute /Ucircumflex /Udieresis /Yacute /Thorn /germandbls /agrave /aacute /acircumflex /atilde /adieresis /aring /ae /ccedilla /egrave /eacute /ecircumflex /edieresis /igrave /iacute /icircumflex /idieresis /eth /ntilde /ograve /oacute /ocircumflex /otilde /odieresis /divide /oslash /ugrave /uacute /ucircumflex /udieresis /yacute /thorn /ydieresis';
/** A form as Acrobat writes it: its font table, a calculated field, two hidden ones and a list. */
const acrobatForm = (encoding = `/Encoding << /Type /Encoding /Differences [${ACROBAT_NAMES}] >>`) => {
  const box = (name, y, more, f = 4) => `<< /Type /Annot /Subtype /Widget /T (${name}) /Rect [72 ${y} 300 ${y + 22}] /P 3 0 R /F ${f} /DA (/Helv 11 Tf 0 g) ${more} >>`;
  const kids = '5 0 R 6 0 R 7 0 R 8 0 R 9 0 R 10 0 R';
  return write([
    `<< /Type /Catalog /Pages 2 0 R /AcroForm << /Fields [${kids}] /CO [7 0 R] /DA (/Helv 11 Tf 0 g) /DR << /Font << /Helv 4 0 R >> >> >> >>`,
    '<< /Type /Pages /Kids [3 0 R] /Count 1 /MediaBox [0 0 612 792] >>',
    `<< /Type /Page /Parent 2 0 R /Annots [${kids}] >>`,
    `<< /Type /Font /Subtype /Type1 /BaseFont /Helvetica ${encoding} >>`,
    box('amount', 700, '/FT /Tx'),
    box('price', 650, '/FT /Tx /V (10)'),
    box('total', 600, '/FT /Tx /V (10) /AA << /C << /S /JavaScript /JS (x) >> >>'),
    box('hidden', 550, '/FT /Tx /V (internal)', 2),
    box('noView', 500, '/FT /Tx /V (internal)', 32),
    box('coin', 400, '/FT /Ch /Opt [(\\243 pound) (\\200 dot) (yen)]'),
  ]);
};

module.exports = { write, rich, plain, acrobatForm };
