/**
 * Markdown as one HTML file (0.2.5). The page sends HTML that DOMPurify cleaned; it is read here again and only what is on
 * the lists below is written, so the file has no script and loads nothing. No VS Code API: tested with plain Node.
 */

const words = (list: string): ReadonlySet<string> => new Set(list.split(/\s+/));

const TAGS = words(
  'a abbr address article aside b bdi bdo big blockquote br caption center cite code col colgroup dd del details dfn div dl dt em ' +
    'figcaption figure font footer h1 h2 h3 h4 h5 h6 header hgroup hr i img input ins kbd li main mark nav ol p pre q rp rt ruby s samp ' +
    'section small span strike strong sub summary sup table tbody td tfoot th thead time tr tt u ul var wbr ' +
    'math semantics annotation mrow mi mo mn ms mtext mspace msup msub msubsup munder mover munderover mfrac msqrt mroot mtable mtr mtd ' +
    'mlabeledtr mstyle mpadded mphantom menclose mmultiscripts mprescripts none merror',
);
const VOID_TAGS = words('br col hr img input wbr');
const ATTRIBUTES = words(
  'class id name title alt width height align valign style start reversed value type colspan rowspan headers scope span open lang dir role ' +
    'tabindex datetime checked disabled abbr border cellpadding cellspacing bgcolor color size face hidden ' +
    'display encoding mathvariant mathsize mathcolor mathbackground stretchy fence separator lspace rspace minsize maxsize movablelimits ' +
    'accent accentunder displaystyle scriptlevel columnalign rowalign columnspacing rowspacing columnlines rowlines columnspan frame ' +
    'framespacing side depth voffset linethickness notation symmetric largeop',
);
/** What a style attribute could load something with, or hide that with. */
const STYLE_LOADS_RE = /url|image|src\(|import|expression|[\\@]|\/\*/i;
/** A reference that is still there after the page read the value ("&colon;") could hide a scheme or a url(). */
const HIDING_REF_RE = /&(?!amp;|quot;|lt;|gt;|nbsp;)/;
const LINK_RE = /^(https?:|mailto:|tel:|ftp:|[^:]*$|[^:]*[/?#])/i;

const NAME_RE = /(\/?)([a-z][a-z0-9-]*)/iy;
const ATTRIBUTE_RE = /\s+([^\s=>"'<\/]+)(=")?/y;
const TAG_END_RE = /\s*\/?>/y;

export interface MdExportSource {
  /** Local pictures and links are `${base}<number>` in the HTML. */
  base: string;
  /** The picture with this number as a data: URL; undefined when it cannot go into the file. */
  picture(index: number): Promise<string | undefined>;
  /** The link with this number, as the document has it. */
  link(index: number): string | undefined;
  /** Where a link of the document leads from the HTML file; undefined when it stays as it is. */
  relink?(href: string): string | undefined;
}

export interface MdExportBody {
  html: string;
  /** Pictures from the web, now links. */
  web: number;
  /** Pictures that are not in the file. */
  missing: number;
}

/** The link from the file `from` to `to` (URI paths, not encoded; a folder ends with /); undefined on another drive. */
export function mdLinkFrom(from: string, to: string): string | undefined {
  const parts = (p: string): string[] => p.replace(/\/{2,}/g, '/').replace(/^\/[a-z]:/i, (drive) => drive.toLowerCase()).split('/'); // an empty part could start the link with //
  const a = parts(from);
  const b = parts(to);
  if ((a[1].endsWith(':') || b[1].endsWith(':')) && a[1] !== b[1]) return undefined;
  a.pop();
  const name = b.pop() ?? '';
  let same = 0;
  while (same < a.length && a[same] === b[same]) same++;
  return [...a.slice(same).map(() => '..'), ...b.slice(same), name].map(encodeURIComponent).join('/') || './';
}

const plainText = (html: string): string => html.replace(/&quot;/g, '"').replace(/&lt;/g, '<').replace(/&gt;/g, '>').replace(/&nbsp;/g, '\u00a0').replace(/&amp;/g, '&');

const escapeText = (text: string): string => text.replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;').replace(/"/g, '&quot;');

/** The HTML with its pictures inside. `html` is what a browser's innerHTML gives: every value in double quotes. */
export async function finishMdExport(html: string, source: MdExportSource): Promise<MdExportBody> {
  const out: string[] = [];
  const result: MdExportBody = { html: '', web: 0, missing: 0 };
  let inLink = 0;
  let at = 0;
  const fail = (): never => {
    throw new Error('The rendered page has content that is not expected.');
  };
  const indexOf = (value: string): number | undefined => {
    const m = value.startsWith(source.base) ? /^\d+/.exec(value.slice(source.base.length)) : null;
    return m ? Number(m[0]) : undefined;
  };
  for (;;) {
    const open = html.indexOf('<', at);
    out.push(html.slice(at, open < 0 ? undefined : open));
    if (open < 0) break;
    NAME_RE.lastIndex = open + 1;
    const head = NAME_RE.exec(html) ?? fail();
    const close = head[1] === '/';
    const tag = head[2].toLowerCase();
    const attrs = new Map<string, string>();
    let end = NAME_RE.lastIndex;
    for (;;) {
      ATTRIBUTE_RE.lastIndex = end;
      const m = ATTRIBUTE_RE.exec(html);
      if (!m) break;
      end = ATTRIBUTE_RE.lastIndex;
      let value = '';
      if (m[2]) {
        const quote = html.indexOf('"', end);
        if (quote < 0) fail();
        value = html.slice(end, quote);
        end = quote + 1;
      }
      attrs.set(m[1].toLowerCase(), value.replace(/</g, '&lt;'));
    }
    TAG_END_RE.lastIndex = end;
    if (!TAG_END_RE.exec(html)) fail();
    at = TAG_END_RE.lastIndex;

    if (!TAGS.has(tag)) continue;
    if (tag === 'a') inLink = Math.max(0, inLink + (close ? -1 : 1));
    if (close) {
      if (!VOID_TAGS.has(tag)) out.push(`</${tag}>`);
      continue;
    }
    const keep: string[] = [];
    for (const [name, value] of attrs) {
      if (!ATTRIBUTES.has(name) && !/^aria-[a-z]+$/.test(name)) continue;
      if (name === 'style' && (HIDING_REF_RE.test(value) || STYLE_LOADS_RE.test(value.replace(/&\w+;/g, ' ')))) continue;
      keep.push(` ${name}="${value}"`);
    }
    if (tag === 'math') keep.push(' xmlns="http://www.w3.org/1998/Math/MathML"');
    if (tag === 'input') {
      if (attrs.get('type') !== 'checkbox') continue;
      if (!attrs.has('disabled')) keep.push(' disabled=""');
    }
    if (tag === 'a') {
      const index = indexOf(attrs.get('href') ?? '');
      const href = index === undefined ? attrs.get('href') : escapeText(source.link(index) ?? '');
      if (href && LINK_RE.test(href) && !HIDING_REF_RE.test(href)) {
        const moved = source.relink?.(plainText(href));
        keep.push(` href="${moved === undefined ? href : escapeText(moved)}"`);
      }
    }
    if (tag === 'img') {
      const src = attrs.get('src') ?? '';
      const index = indexOf(src);
      const data = index === undefined ? (inertDataUrl(src) ? src : undefined) : await source.picture(index);
      const alt = attrs.get('alt') || attrs.get('title') || 'Picture';
      if (data !== undefined) {
        keep.push(` src="${data}"`);
      } else if (/^https?:/i.test(src) && index === undefined) {
        result.web++;
        out.push(inLink ? `<span>${alt}</span>` : `<a href="${src}">${alt}</a>`);
        continue;
      } else {
        result.missing++;
        out.push(`<span class="missing">${alt}</span>`);
        continue;
      }
    }
    out.push(`<${tag}${keep.join('')}>`);
  }
  result.html = out.join('');
  return result;
}

// ----- pictures -----

const starts = (bytes: Uint8Array, text: string, at = 0): boolean => [...text].every((c, i) => bytes[at + i] === c.charCodeAt(0));

/** A picture file as a data: URL, by its first bytes and not by its name; undefined for any other file. */
export function pictureDataUrl(bytes: Uint8Array): string | undefined {
  const type = starts(bytes, '\x89PNG\r\n\x1a\n')
    ? 'png'
    : starts(bytes, '\xff\xd8\xff')
      ? 'jpeg'
      : starts(bytes, 'GIF8')
        ? 'gif'
        : starts(bytes, 'RIFF') && starts(bytes, 'WEBP', 8)
          ? 'webp'
          : starts(bytes, 'ftypavi', 4)
            ? 'avif'
            : starts(bytes, 'BM')
              ? 'bmp'
              : starts(bytes, '\0\0\x01\0')
                ? 'x-icon'
                : isInertSvg(new TextDecoder().decode(bytes))
                  ? 'svg+xml'
                  : undefined;
  return type && `data:image/${type};base64,${Buffer.from(bytes).toString('base64')}`;
}

/** Comments, CDATA, instructions; or a whole tag (kept) with the text behind it. Text may say onclick="…", for example in a diagram. */
const SVG_TEXT_RE = /(?:<!--[\s\S]*?(?:-->|$)|<!\[CDATA\[[\s\S]*?(?:\]\]>|$)|<\?[\s\S]*?(?:\?>|$)|(<[^"'<>]*(?:(?:"[^"<]*"|'[^'<]*')[^"'<>]*)*>))[^<]*/g;

/** In an <img> a browser runs no script of an SVG and loads nothing for it; one with a script stays out all the same. */
function isInertSvg(text: string): boolean {
  if (!/^\uFEFF?\s*(<\?xml|<!--|<!DOCTYPE|<svg[\s>])/i.test(text) || !/<svg[\s>]/i.test(text)) return false;
  return !/<([^\s<>/=:'"!?]+:)?(script|foreignObject[^>]*\bsrc|iframe|embed|object)[\s>/]|<!ENTITY/i.test(text) && !/[\s"'/]on[a-z]+\s*=\s*["']|(java|vb)script:/i.test(text.replace(SVG_TEXT_RE, '$1'));
}

function inertDataUrl(src: string): boolean {
  if (/^data:image\/(png|jpe?g|gif|webp|avif|bmp|apng|x-icon|vnd\.microsoft\.icon);base64,[a-z0-9+/=%\s]*$/i.test(src)) return true;
  const svg = /^data:image\/svg\+xml((?:;[a-z0-9=-]+)*),/i.exec(src);
  if (!svg) return false;
  const body = src.slice(svg[0].length).replace(/&quot;/g, '"').replace(/&lt;/g, '<').replace(/&gt;/g, '>').replace(/&amp;/g, '&');
  try {
    const plain = decodeURIComponent(body);
    return isInertSvg(/;base64/i.test(svg[1]) ? Buffer.from(plain, 'base64').toString('utf8') : plain);
  } catch {
    return false;
  }
}

// ----- the page -----

/** The whole file. The policy in it is a second lock: a browser loads nothing and runs nothing. */
export function mdExportPage(title: string, body: string): string {
  return `<!DOCTYPE html>
<html>
<head>
<meta charset="utf-8">
<meta http-equiv="Content-Security-Policy" content="default-src 'none'; img-src data:; style-src 'unsafe-inline'; base-uri 'none'; form-action 'none'">
<meta name="viewport" content="width=device-width, initial-scale=1">
<title>${escapeText(title)}</title>
<style>
${PAGE_CSS}</style>
</head>
<body>
<main>
${body.trim()}
</main>
</body>
</html>
`;
}

const LIGHT = `--page:#fff;--text:#1f2328;--muted:#59636e;--line:#d1d9e0;--soft:#f6f8fa;--link:#0969da;--note:#0969da;--tip:#1a7f37;--important:#8250df;--warning:#9a6700;--caution:#cf222e;--keyword:#cf222e;--string:#0a3069;--number:#0550ae;--function:#8250df;--type:#953800;--added:#dafbe1;--deleted:#ffebe9`;
const PAGE_CSS = `:root{color-scheme:light dark;${LIGHT}}
@media (prefers-color-scheme:dark){:root{--page:#0d1117;--text:#e6edf3;--muted:#9198a1;--line:#3d444d;--soft:#161b22;--link:#4493f8;--note:#4493f8;--tip:#3fb950;--important:#ab7df8;--warning:#d29922;--caution:#f85149;--keyword:#ff7b72;--string:#a5d6ff;--number:#79c0ff;--function:#d2a8ff;--type:#ffa657;--added:#033a16;--deleted:#67060c}}
@media print{:root{color-scheme:light;${LIGHT}}}
body{margin:0;background:var(--page);color:var(--text);font:16px/1.6 system-ui,-apple-system,"Segoe UI",Roboto,"Helvetica Neue",Arial,sans-serif;overflow-wrap:break-word}
main{max-width:880px;margin:0 auto;padding:40px 24px}
h1,h2,h3,h4,h5,h6{margin:1.6em 0 .6em;line-height:1.25;font-weight:600}
h1{font-size:2em}h2{font-size:1.5em}h3{font-size:1.25em}h4{font-size:1em}h5{font-size:.9em}h6{font-size:.85em;color:var(--muted)}
h1,h2{padding-bottom:.3em;border-bottom:1px solid var(--line)}
main>:first-child{margin-top:0}
p,ul,ol,dl,pre,table,blockquote,details,.math-block,.mermaid{margin:0 0 1em}
li>ul,li>ol{margin-bottom:0}
a{color:var(--link)}
img{max-width:100%;height:auto}
hr{height:0;margin:2em 0;border:0;border-top:1px solid var(--line)}
blockquote{padding:0 1em;border-inline-start:4px solid var(--line);color:var(--muted)}
table{display:block;width:max-content;max-width:100%;overflow:auto;border-collapse:collapse}
th,td{padding:6px 13px;border:1px solid var(--line);text-align:start}
th,tr:nth-child(2n){background:var(--soft)}
td>:last-child,li>:last-child,blockquote>:last-child,.markdown-alert>:last-child{margin-bottom:0}
code,kbd,pre,samp{font-family:ui-monospace,"Cascadia Mono",Consolas,Menlo,monospace;font-size:.875em}
code,kbd{padding:.2em .4em;border-radius:6px;background:var(--soft)}
kbd{border:1px solid var(--line)}
pre{padding:16px;overflow:auto;border-radius:6px;background:var(--soft);line-height:1.45}
pre code{padding:0;background:none;font-size:1em}
.contains-task-list{padding-inline-start:1.6em}
.task-list-item{list-style:none}
.task-list-item>input,.task-list-item>p>input{margin:0 .4em 0 -1.4em}
.math-block{overflow:auto;text-align:center}
.mermaid{text-align:center}
.mermaid img{border-radius:6px}
.missing{padding:0 .4em;border:1px dashed var(--line);color:var(--muted)}
.footnotes{color:var(--muted);font-size:.875em}
.footnote-ref a{text-decoration:none}
.front-matter{font-size:.875em}
.markdown-alert{margin:0 0 1em;padding:.5em 1em;border-inline-start:4px solid var(--alert,var(--note))}
.markdown-alert-title{margin-bottom:.4em;color:var(--alert,var(--note));font-weight:600}
.markdown-alert-tip{--alert:var(--tip)}.markdown-alert-important{--alert:var(--important)}.markdown-alert-warning{--alert:var(--warning)}.markdown-alert-caution{--alert:var(--caution)}
.hljs-comment,.hljs-quote,.hljs-meta{color:var(--muted)}
.hljs-keyword,.hljs-literal,.hljs-selector-tag,.hljs-doctag,.hljs-template-tag,.hljs-name{color:var(--keyword)}
.hljs-string,.hljs-regexp,.hljs-char{color:var(--string)}
.hljs-number,.hljs-symbol,.hljs-bullet,.hljs-attr,.hljs-attribute,.hljs-variable,.hljs-template-variable,.hljs-property{color:var(--number)}
.hljs-title,.hljs-section{color:var(--function)}
.hljs-type,.hljs-built_in,.hljs-title.class_{color:var(--type)}
.hljs-addition{background:var(--added)}.hljs-deletion{background:var(--deleted)}
.hljs-emphasis{font-style:italic}.hljs-strong{font-weight:600}
@media print{main{max-width:none;padding:0}pre{white-space:pre-wrap}table,pre,img,.markdown-alert{break-inside:avoid}h1,h2,h3{break-after:avoid}}
`;
