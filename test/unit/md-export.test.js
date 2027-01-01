// Markdown saved as one HTML file (0.2.5, src/renderers/md-export.ts): only listed tags and attributes, no script, nothing loaded.
'use strict';
const { test } = require('node:test');
const assert = require('node:assert/strict');
const X = require('../.out/md-export.js');

const base = 'https://0123.invalid/';
const PNG = Buffer.from('iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mNk+M9QDwADhgGAWjR9awAAAABJRU5ErkJggg==', 'base64');
const run = (html, pictures = [], links = []) => X.finishMdExport(html, { base, picture: async (i) => pictures[i], link: (i) => links[i] });

test('the content stays as it is; numbered pictures go in as data, numbered links get their own address back', async () => {
  const data = X.pictureDataUrl(PNG);
  const html = `<h1 id="a">T &amp; x</h1>\n<p style="text-align:center"><img src="${base}0?x" alt="p" title="t"> <a href="${base}1">l</a></p><br><input type="checkbox" checked="">`;
  const out = await run(html, [data], ['', 'a "b".png']);
  assert.equal(out.html, `<h1 id="a">T &amp; x</h1>\n<p style="text-align:center"><img alt="p" title="t" src="${data}"> <a href="a &quot;b&quot;.png">l</a></p><br><input type="checkbox" checked="" disabled="">`);
  assert.deepEqual([out.web, out.missing], [0, 0]);
});

test('what could run or load is not written, whatever the page sent', async () => {
  const bad = [
    '<script>a</script>', '<iframe src="https://a.b/"></iframe>', '<link href="https://a.b/c.css" rel="stylesheet">', '<meta http-equiv="refresh" content="0;url=https://a.b">',
    '<p onclick="x()">a</p>', '<a href="javascript:x()">a</a>', '<a href="java&colon;x">a</a>', '<a href="data:text/html,x">a</a>', '<a ping="https://a.b/" href="#x">a</a>',
    '<div style="background:url(https://a.b/c)">a</div>', '<div style="background:u\\72l(x)">a</div>', '<table background="https://a.b/c.png"></table>',
    '<img srcset="https://a.b/c.png 2x" src="javascript:x">', '<svg><image href="https://a.b/c.png"></image></svg>', '<form action="https://a.b/"><button formaction="https://a.b">x</button></form>',
    '<video poster="https://a.b/c.png" src="https://a.b/v.mp4"></video>', '<input type="image" src="https://a.b/c.png">', '<style>p{}</style>',
    '<img src="data:text/html,x">', `<img src="data:image/svg+xml,${encodeURIComponent('<svg xmlns="http://www.w3.org/2000/svg"><script>1</script></svg>')}">`,
  ];
  for (const html of bad) {
    const out = (await run(html)).html;
    assert.doesNotMatch(out, /<(script|iframe|link|meta|svg|form|button|video|style|input)|https:|javascript|java&|data:|onclick|ping|url|srcset|background/i, html);
  }
  for (const html of ['<!-- x -->', '<p', '<p a="b>', '<p a=b>', '<?x?>', '< p>']) await assert.rejects(run(html), /not expected/, html);
});

test('pictures from the web are links, inside a link only their text; missing ones are said', async () => {
  const out = await run(`<img src="https://a.b/c.png?a=1&amp;b" alt="Build"><a href="#x"><img src="https://a.b/d.png"></a><img src="${base}0" alt="gone">`);
  assert.equal(out.html, '<a href="https://a.b/c.png?a=1&amp;b">Build</a><a href="#x"><span>Picture</span></a><span class="missing">gone</span>');
  assert.deepEqual([out.web, out.missing], [2, 1]);
});

test('a picture is known by its bytes', () => {
  const svg = (s) => X.pictureDataUrl(new TextEncoder().encode(s));
  assert.match(X.pictureDataUrl(PNG), /^data:image\/png;base64,iVBOR/);
  assert.match(svg('<?xml version="1.0"?>\n<!-- a -->\n<svg xmlns="http://www.w3.org/2000/svg"/>'), /^data:image\/svg\+xml;base64,/);
  for (const s of ['secret', '<html><svg></svg></html>', '<svg><script/></svg>', '<svg onload="x()"/>', '<svg><a href="javascript:x"/></svg>', '<!DOCTYPE svg [<!ENTITY a "b">]><svg/>', '']) assert.equal(svg(s), undefined, s);
});

test('the page: title escaped, a policy that allows only its own styles and data pictures, no script', () => {
  const page = X.mdExportPage('</title><script>', '<p>x</p>');
  assert.match(page, /<title>&lt;\/title&gt;&lt;script&gt;<\/title>/);
  assert.match(page, /content="default-src 'none'; img-src data:; style-src 'unsafe-inline'; base-uri 'none'; form-action 'none'"/);
  assert.doesNotMatch(page, /<script|https?:|url\(|@import/i);
});

test('a style with a character reference that a browser would not write is not kept', async () => {
  for (const style of ['background:&#x75;rl(//a.b)', 'background:u&bsol;72l(//a.b)']) assert.equal((await run(`<p style="${style}">a</p>`)).html, '<p>a</p>');
  assert.equal((await run('<p style="font-family:&quot;A &amp; B&quot;">a</p>')).html, '<p style="font-family:&quot;A &amp; B&quot;">a</p>');
});

test('an SVG: words in its texts are no attributes; a real attribute is found behind tricks', () => {
  const ok = (s) => X.pictureDataUrl(new TextEncoder().encode(`<svg xmlns="http://www.w3.org/2000/svg">${s}</svg>`)) !== undefined;
  for (const s of ['<text>set onclick="go"</text>', '<text>one = "1" javascript: x</text>', '<!-- onload="x" --><path d="M0 0"/>', '<text a="1>2">on="x"</text>']) assert.equal(ok(s), true, s);
  for (const s of ['<g onload="x"/>', "<g a='>' onload='x'/>", '<g a=">" onload="x"/>', "<!-- ' --><g a=\"'>\" onload=\"x\"/>", '<![CDATA[<!--]]><g onload="x"/><![CDATA[-->]]>', '<?a <!-- ?><g onload="x"/><!-- -->', '<a href="javascript:x"/>', '<text>a</text><script/>', '<g a="\n>"\nonload\n=\n"x"/>', '<g onload="x"']) assert.equal(ok(s), false, s);
});

test('a link for an HTML file in another folder: relative, or the whole address on another drive', () => {
  const link = (from, to) => X.mdLinkFrom(from, to);
  assert.equal(link('/c:/a/out/x.html', '/c:/a/docs/b c.md'), '../docs/b%20c.md');
  assert.equal(link('/C:/a/x.html', '/c:/a/b:c.md'), 'b%3Ac.md');
  assert.equal(link('/a/x.html', '/a/'), './');
  assert.equal(link('/a/x.html', '/b/c/'), '../b/c/');
  assert.equal(link('/d:/x.html', '/c:/a/b.md'), undefined);
});
