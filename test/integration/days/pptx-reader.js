// Reads a .pptx file without any code of FileStudio: what the long sessions (pptx.js) compare with their own expectation,
// and `problems`, rules of the format that every saved file must keep (ECMA-376, [MS-PPTX]).
'use strict';
const path = require('node:path').posix;
const ExcelJS = require('exceljs');
const JSZip = require('jszip');

const PT = 12700;
const decode = (s) => s.replace(/&(?:#x([0-9a-f]+)|#(\d+)|(\w+));/gi, (_, hex, dec, name) => (hex ? String.fromCodePoint(parseInt(hex, 16)) : dec ? String.fromCodePoint(Number(dec)) : { lt: '<', gt: '>', amp: '&', quot: '"', apos: "'" }[name]));

/** { name, at: {…attributes}, kids, text, up }. Throws when the XML is not well formed. */
function parse(xml) {
  const root = { name: '', at: {}, kids: [], text: '' };
  let at = root;
  const re = /<!--[\s\S]*?-->|<\?[\s\S]*?\?>|<!\[CDATA\[([\s\S]*?)\]\]>|<(\/?)([\w:.-]+)((?:\s+[\w:.-]+\s*=\s*(?:"[^"<]*"|'[^'<]*'))*)\s*(\/?)>|([^<]+)/gy;
  let end = xml.charCodeAt(0) === 0xfeff ? 1 : 0;
  for (re.lastIndex = end; end < xml.length; end = re.lastIndex) {
    const m = re.exec(xml);
    if (!m) throw new Error(`not well formed at ${end}: ${xml.slice(end, end + 60)}`);
    if (m[1] !== undefined) at.text += m[1];
    else if (m[6] !== undefined) at.text += decode(m[6]);
    else if (m[2]) {
      if (at.name !== m[3]) throw new Error(`</${m[3]}> closes <${at.name}>`);
      at = at.up;
    } else if (m[3]) {
      const node = { name: m[3], at: {}, kids: [], text: '', up: at };
      for (const a of m[4].matchAll(/([\w:.-]+)\s*=\s*(?:"([^"]*)"|'([^']*)')/g)) {
        if (a[1] in node.at) throw new Error(`<${node.name}> has ${a[1]} twice`);
        node.at[a[1]] = decode(a[2] ?? a[3]);
      }
      at.kids.push(node);
      if (!m[5]) at = node;
    }
  }
  if (at !== root || root.kids.length !== 1) throw new Error(`<${at.name}> is not closed`);
  return root.kids[0];
}
const kid = (n, name) => n?.kids.find((k) => k.name === name);
const kids = (n, name) => (n ? n.kids.filter((k) => k.name === name) : []);
const way = (n, ...names) => names.reduce(kid, n);
function* all(n) {
  yield n;
  for (const k of n.kids) yield* all(k);
}

const color = (n) => {
  const c = n && n.kids[0];
  return c ? c.at.val : undefined;
};
/** 'none', a colour, '(other)' or undefined = not given. */
const fillOf = (n) => {
  const f = n?.kids.find((k) => /^a:(?:no|solid|grad|blip|patt|grp)Fill$/.test(k.name));
  return !f ? undefined : f.name === 'a:noFill' ? 'none' : f.name === 'a:solidFill' ? color(f) : '(other)';
};

/** Opens the package: `part(name)` = parsed XML, `rels(name)`. */
async function openPackage(bytes) {
  const zip = await JSZip.loadAsync(bytes);
  const names = Object.keys(zip.files).filter((n) => !zip.files[n].dir);
  const parts = new Map();
  for (const name of names) if (/\.(?:xml|rels)$/.test(name)) parts.set(name, parse(await zip.file(name).async('string')));
  const rels = (name) => {
    const { dir, base } = path.parse(name);
    const root = parts.get(name ? path.join(dir, '_rels', `${base}.rels`) : '_rels/.rels');
    return (root?.kids ?? []).map((r) => ({ id: r.at.Id, type: r.at.Type.split('/').pop(), external: r.at.TargetMode === 'External', target: r.at.TargetMode === 'External' ? r.at.Target : r.at.Target.startsWith('/') ? r.at.Target.slice(1) : path.join(dir, r.at.Target) }));
  };
  return { zip, names, part: (n) => parts.get(n), rels };
}

/** @returns {Promise<object>} the deck as plain data: points, texts, formats as the file gives them. */
async function readDeck(bytes) {
  const pkg = await openPackage(bytes);
  const pres = pkg.part('ppt/presentation.xml');
  const presRels = pkg.rels('ppt/presentation.xml');
  const size = kid(pres, 'p:sldSz').at;
  const deck = { w: size.cx / PT, h: size.cy / PT, slides: [], sections: [] };
  const authors = new Map();
  for (const r of presRels) {
    if (r.type !== 'commentAuthors' && r.type !== 'authors') continue;
    for (const a of pkg.part(r.target).kids) authors.set(a.at.id, a.at.name);
  }
  const ids = [];
  for (const s of kids(kid(pres, 'p:sldIdLst'), 'p:sldId')) {
    ids.push(s.at.id);
    deck.slides.push(await readSlide(pkg, presRels.find((r) => r.id === s.at['r:id']).target, authors));
  }
  const list = [...all(pres)].find((n) => n.name === 'p14:sectionLst');
  for (const s of list?.kids ?? []) deck.sections.push({ name: s.at.name, slides: kid(s, 'p14:sldIdLst').kids.map((k) => ids.indexOf(k.at.id)) });
  return deck;
}

async function readSlide(pkg, name, authors) {
  const root = pkg.part(name);
  const rels = pkg.rels(name);
  const layout = rels.find((r) => r.type === 'slideLayout').target;
  const master = pkg.rels(layout).find((r) => r.type === 'slideMaster').target;
  const phs = [layout, master].map((p) => [...all(pkg.part(p))].filter((n) => n.name === 'p:sp' && way(n, 'p:nvSpPr', 'p:nvPr', 'p:ph')));
  const inherited = (ph) => {
    const same = { ctrTitle: 'title', subTitle: 'body', obj: 'body' };
    const type = ph.at.type ?? 'obj';
    for (const [i, list] of phs.entries()) {
      const hit = list.find((n) => {
        const o = way(n, 'p:nvSpPr', 'p:nvPr', 'p:ph').at;
        return i === 0 ? (ph.at.idx !== undefined ? o.idx === ph.at.idx : (o.type ?? 'obj') === type) : (same[type] ?? type) === (o.type ?? 'obj');
      });
      const x = way(hit, 'p:spPr', 'a:xfrm');
      if (x) return x;
    }
    return undefined;
  };
  const link = (n) => {
    if (!n) return undefined;
    const rel = rels.find((r) => r.id === n.at['r:id']);
    return rel ? (rel.external ? rel.target : `#${rel.type}`) : n.at.action ?? '';
  };
  const box = (x) => {
    if (!x) return {};
    const [o, e] = [kid(x, 'a:off').at, kid(x, 'a:ext').at];
    return { x: o.x / PT, y: o.y / PT, w: e.cx / PT, h: e.cy / PT, rot: (x.at.rot ?? 0) / 60000, flipH: x.at.flipH === '1', flipV: x.at.flipV === '1' };
  };
  const text = (body) => kids(body, 'a:p').map((p) => {
    const pr = kid(p, 'a:pPr');
    const runs = [];
    for (const r of p.kids) {
      if (!/^a:(?:r|br|fld)$/.test(r.name)) continue;
      const rp = kid(r, 'a:rPr');
      const a = rp?.at ?? {};
      const fmt = {
        ...(a.b === '1' ? { b: true } : {}), ...(a.i === '1' ? { i: true } : {}), ...(a.u && a.u !== 'none' ? { u: true } : {}), ...(a.strike && a.strike !== 'noStrike' ? { strike: true } : {}),
        ...(a.sz ? { sz: a.sz / 100 } : {}), ...(Number(a.baseline) ? { sup: Number(a.baseline) } : {}), ...(fillOf(rp) ? { color: fillOf(rp) } : {}), ...(kid(rp, 'a:highlight') ? { hl: color(kid(rp, 'a:highlight')) } : {}),
        ...(kid(rp, 'a:latin') ? { font: kid(rp, 'a:latin').at.typeface } : {}), ...(kid(rp, 'a:hlinkClick') ? { link: link(kid(rp, 'a:hlinkClick')) } : {}),
      };
      const t = r.name === 'a:br' ? '\v' : kid(r, 'a:t')?.text ?? '';
      const last = runs[runs.length - 1];
      if (r.name === 'a:br' && last) last.t += t; // the format of a line break is not seen
      else if (last && JSON.stringify({ ...last, t: '' }) === JSON.stringify({ t: '', ...fmt })) last.t += t;
      else if (t) runs.push({ t, ...fmt });
    }
    const bu = pr?.kids.find((k) => /^a:bu(?:None|Char|AutoNum)$/.test(k.name));
    return { runs, algn: pr?.at.algn, lvl: Number(pr?.at.lvl ?? 0), bu: bu && (bu.at.char ?? bu.at.type ?? 'none') };
  });
  const shapes = async (tree, map) => {
    const out = [];
    for (const n of tree.kids) {
      const tag = n.name.slice(2);
      if (!['sp', 'cxnSp', 'pic', 'graphicFrame', 'grpSp'].includes(tag)) continue;
      const nv = n.kids[0];
      const c = kid(nv, 'p:cNvPr');
      const ph = way(nv, 'p:nvPr', 'p:ph');
      const pr = kid(n, 'p:spPr');
      const own = tag === 'grpSp' ? way(n, 'p:grpSpPr', 'a:xfrm') : tag === 'graphicFrame' ? kid(n, 'p:xfrm') : kid(pr, 'a:xfrm');
      const b = box(own ?? (ph && inherited(ph)));
      const s = { id: c.at.id, tag, ...(map ? { ...b, ...map(b) } : b), alt: c.at.descr ?? '', link: link(kid(c, 'a:hlinkClick')) };
      if (pr) Object.assign(s, { geom: kid(pr, 'a:prstGeom')?.at.prst, fill: fillOf(pr), line: fillOf(kid(pr, 'a:ln')), lineW: kid(pr, 'a:ln')?.at.w && kid(pr, 'a:ln').at.w / PT });
      if (tag === 'cxnSp') for (const [key, e] of [['st', 'a:stCxn'], ['end', 'a:endCxn']]) { const at = way(nv, 'p:cNvCxnSpPr', e)?.at; if (at) s[key] = `${at.id}:${at.idx}`; }
      if (kid(n, 'p:txBody')) s.text = text(kid(n, 'p:txBody'));
      if (tag === 'pic') {
        const r = way(n, 'p:blipFill', 'a:srcRect')?.at ?? {};
        s.crop = ['l', 't', 'r', 'b'].map((k) => (r[k] ?? 0) / 100000);
        s.media = pkg.zip.file(rels.find((x) => x.id === way(n, 'p:blipFill', 'a:blip').at['r:embed']).target)._data.uncompressedSize;
      }
      if (tag === 'grpSp') {
        const x = way(n, 'p:grpSpPr', 'a:xfrm');
        const [o, e] = [kid(x, 'a:chOff').at, kid(x, 'a:chExt').at].map((v) => Object.values(v).map((k) => k / PT));
        const [kx, ky] = [s.w / e[0], s.h / e[1]];
        s.kids = await shapes(n, (k) => ({ x: s.x + (k.x - o[0]) * kx, y: s.y + (k.y - o[1]) * ky, w: k.w * kx, h: k.h * ky }));
      }
      const data = way(n, 'a:graphic', 'a:graphicData');
      const tbl = kid(data, 'a:tbl');
      if (tbl) s.table = kids(tbl, 'a:tr').map((tr) => kids(tr, 'a:tc').map((tc) => ({ text: text(kid(tc, 'a:txBody')), fill: fillOf(kid(tc, 'a:tcPr')), span: `${tc.at.rowSpan ?? 1}x${tc.at.gridSpan ?? 1}`, ...(tc.at.hMerge === '1' || tc.at.vMerge === '1' ? { merged: true } : {}) })));
      const chart = kid(data, 'c:chart');
      if (chart) s.chart = await readChart(pkg, rels.find((r) => r.id === chart.at['r:id']).target);
      out.push(s);
    }
    return out;
  };
  const notesPart = rels.find((r) => r.type === 'notesSlide')?.target;
  const notes = notesPart && [...all(pkg.part(notesPart))].find((n) => n.name === 'p:sp' && way(n, 'p:nvSpPr', 'p:nvPr', 'p:ph')?.at.type === 'body');
  const comments = [];
  for (const r of rels) {
    if (r.type !== 'comments') continue;
    for (const c of kids(pkg.part(r.target), 'p188:cm')) comments.push(...[c, ...(kid(c, 'p188:replyLst')?.kids ?? [])].map((x, i) => ({ who: authors.get(x.at.authorId), answer: i > 0, text: kids(kid(x, 'p188:txBody'), 'a:p').map((p) => p.kids.map((k) => kid(k, 'a:t')?.text ?? '').join('')).join('\n') })));
    const old = kids(pkg.part(r.target), 'p:cm').map((x) => ({ id: `${x.at.authorId}:${x.at.idx}`, up: [...all(x)].filter((n) => n.name === 'p15:parentCm').map((n) => `${n.at.authorId}:${n.at.idx}`)[0], who: authors.get(x.at.authorId), text: kid(x, 'p:text').text }));
    for (const c of old.filter((x) => !x.up)) comments.push(...[c, ...old.filter((x) => x.up === c.id)].map((x) => ({ who: x.who, answer: !!x.up, text: x.text })));
  }
  const bg = way(root, 'p:cSld', 'p:bg', 'p:bgPr');
  return { layout, hidden: root.at.show === '0', bg: fillOf(bg), shapes: await shapes(way(root, 'p:cSld', 'p:spTree')), notes: notes ? text(kid(notes, 'p:txBody')).map((p) => p.runs.map((r) => r.t).join('')).join('\n') : '', comments };
}

async function readChart(pkg, name) {
  const root = pkg.part(name);
  const plot = [...all(root)].find((n) => n.name === 'c:plotArea').kids.find((n) => /Chart$/.test(n.name));
  const points = (n) => {
    const cache = [...all(n)].find((x) => /^c:(?:str|num)(?:Cache|Lit)$/.test(x.name));
    const out = Array(Number(kid(cache, 'c:ptCount')?.at.val ?? 0)).fill(null);
    for (const p of kids(cache, 'c:pt')) out[p.at.idx] = kid(p, 'c:v').text;
    return out;
  };
  const series = kids(plot, 'c:ser').map((s) => ({ name: points(kid(s, 'c:tx'))[0], values: points(kid(s, 'c:val')).map((v) => (v === null ? null : Number(v))) }));
  const title = way(root, 'c:chart', 'c:title');
  const out = { title: title ? [...all(title)].filter((n) => n.name === 'a:t').map((n) => n.text).join('') : null, type: `${plot.name.slice(2)} ${kid(plot, 'c:barDir')?.at.val ?? ''}`.trim(), cats: points(kid(kid(plot, 'c:ser'), 'c:cat')), series };
  const book = pkg.rels(name).find((r) => r.type === 'package');
  if (book) {
    const workbook = new ExcelJS.Workbook();
    await workbook.xlsx.load(await pkg.zip.file(book.target).async('nodebuffer'));
    const cell = (r, c) => workbook.worksheets[0].getRow(r).getCell(c).value;
    const inBook = { cats: out.cats.map((_, i) => String(cell(i + 2, 1))), series: series.map((s, c) => ({ name: String(cell(1, c + 2)), values: s.values.map((_, i) => cell(i + 2, c + 2)) })) };
    if (JSON.stringify(inBook) !== JSON.stringify({ cats: out.cats, series })) out.bookDiffers = inBook;
  }
  return out;
}

/** What is wrong with the package: every saved file must give an empty list. */
async function problems(bytes) {
  const out = [];
  const pkg = await openPackage(bytes);
  const types = pkg.part('[Content_Types].xml').kids;
  const defaults = new Set(kids({ kids: types }, 'Default').map((d) => d.at.Extension.toLowerCase()));
  const overrides = types.filter((t) => t.name === 'Override').map((t) => t.at.PartName.slice(1));
  for (const o of overrides) if (!pkg.names.includes(o)) out.push(`the content types name ${o}, which is not there`);
  if (new Set(overrides).size !== overrides.length) out.push('a part has two content types');
  for (const name of pkg.names) if (name !== '[Content_Types].xml' && !overrides.includes(name) && !defaults.has(name.split('.').pop().toLowerCase())) out.push(`${name} has no content type`);
  const seen = new Set(['[Content_Types].xml']);
  const visit = (name) => {
    for (const r of pkg.rels(name)) {
      if (r.external || seen.has(r.target)) continue;
      if (!pkg.names.includes(r.target)) out.push(`${name || 'the package'} points to ${r.target}, which is not there`);
      seen.add(r.target);
      visit(r.target);
    }
  };
  visit('');
  for (const name of pkg.names) {
    if (!name.endsWith('.rels') && !seen.has(name)) out.push(`nothing points to ${name}`);
    const root = name.endsWith('.xml') && name.startsWith('ppt/') ? pkg.part(name) : undefined;
    if (!root) continue;
    const rels = new Set(pkg.rels(name).map((r) => r.id));
    const ids = new Set();
    for (const n of all(root)) {
      for (const [key, v] of Object.entries(n.at)) if (/^r:/.test(key) && v && !rels.has(v)) out.push(`${name}: <${n.name}> uses ${v}, which is no relation`);
      if (n.name !== 'p:cNvPr') continue;
      if (ids.has(n.at.id)) out.push(`${name}: two objects have the id ${n.at.id}`);
      ids.add(n.at.id);
    }
    for (const n of all(root)) if (/^a:(?:st|end)Cxn$/.test(n.name) && !ids.has(n.at.id)) out.push(`${name}: a connector ends at the object ${n.at.id}, which is not there`);
    if (/slides\/slide\d+\.xml$/.test(name) && pkg.rels(name).filter((r) => r.type === 'slideLayout').length !== 1) out.push(`${name} has not one layout`);
  }
  const pres = pkg.part('ppt/presentation.xml');
  const slideIds = kids(kid(pres, 'p:sldIdLst'), 'p:sldId').map((s) => Number(s.at.id));
  if (new Set(slideIds).size !== slideIds.length || slideIds.some((i) => i < 256 || i >= 2147483648)) out.push(`the slide numbers are wrong: ${slideIds}`);
  const sections = [...all(pres)].filter((n) => n.name === 'p14:section');
  const inSections = sections.flatMap((s) => kid(s, 'p14:sldIdLst').kids.map((k) => Number(k.at.id)));
  if (sections.length && inSections.join() !== slideIds.join()) out.push(`the sections hold ${inSections}, the presentation ${slideIds}`);
  if (new Set(sections.map((s) => s.at.id)).size !== sections.length) out.push('two sections have the same id');
  return out;
}

module.exports = { readDeck, problems };
