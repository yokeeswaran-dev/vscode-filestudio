// .docx -> HTML via mammoth (read-only view).
//
// Pure module (no `vscode` import). Images are embedded as data: URIs so the webview
// needs no extra resource roots; formats browsers cannot show (EMF/WMF/TIFF) and linked
// pictures (not stored in the package) become a labelled placeholder image plus a warning.
// Failures throw a descriptive Error that the provider shows in the webview's error view. A 0-byte file is not a
// failure: Word opens it as an empty document, so it converts to an empty page.

// ===== IMPORTS =====

import type Mammoth from 'mammoth';

// ===== TYPES =====

export interface DocxResult {
  html: string;
  /** Conversion warnings reported by mammoth. */
  warnings: string[];
}

// ===== IMPLEMENTATION =====

// ===== STYLE MAP =====

/**
 * Word styles -> HTML. Matching on style names is case-insensitive in mammoth; entries are
 * tried before mammoth's default map (which still handles lists, footnotes, etc.).
 */
const STYLE_MAP: string[] = [
  // Document title block
  "p[style-name='Title'] => h1.doc-title:fresh",
  "p[style-name='Subtitle'] => p.doc-subtitle:fresh",

  // Headings (style names and the built-in style ids)
  "p[style-name='Heading 1'] => h1:fresh",
  "p[style-name='Heading 2'] => h2:fresh",
  "p[style-name='Heading 3'] => h3:fresh",
  "p[style-name='Heading 4'] => h4:fresh",
  "p[style-name='Heading 5'] => h5:fresh",
  "p[style-name='Heading 6'] => h6:fresh",
  'p.Heading1 => h1:fresh',
  'p.Heading2 => h2:fresh',
  'p.Heading3 => h3:fresh',
  'p.Heading4 => h4:fresh',
  'p.Heading5 => h5:fresh',
  'p.Heading6 => h6:fresh',
  "p[style-name='TOC Heading'] => h2.doc-toc-heading:fresh",

  // Quotes
  "p[style-name='Quote'] => blockquote > p:fresh",
  "p[style-name='Intense Quote'] => blockquote.intense > p:fresh",
  "p[style-name='Block Text'] => blockquote > p:fresh",

  // Code-ish paragraph styles: consecutive paragraphs merge into one <pre>
  "p[style-name='Code'] => pre:separator('\\n')",
  "p[style-name='Code Block'] => pre:separator('\\n')",
  "p[style-name='Source Code'] => pre:separator('\\n')",
  "p[style-name='HTML Preformatted'] => pre:separator('\\n')",
  "p[style-name='Plain Text'] => pre:separator('\\n')",
  "p[style-name='Macro Text'] => pre:separator('\\n')",

  // Captions / misc paragraphs
  "p[style-name='Caption'] => p.doc-caption:fresh",

  // Character styles
  "r[style-name='Strong'] => strong",
  "r[style-name='Emphasis'] => em",
  "r[style-name='Intense Emphasis'] => strong > em",
  "r[style-name='Subtle Emphasis'] => em",
  "r[style-name='Book Title'] => cite",
  "r[style-name='Code Char'] => code",
  "r[style-name='HTML Code'] => code",
  "r[style-name='Source Code Char'] => code",
  "r[style-name='Verbatim Char'] => code",
  "r[style-name='HTML Keyboard'] => kbd",
  "r[style-name='HTML Variable'] => var",

  // Direct formatting mammoth ignores by default
  'u => u',
  'strike => s',
  'highlight => mark',

  // Page and column breaks: mammoth drops them, which glues the words on either side
  // together ("Before break|After" -> "Before breakAfter"); a line break keeps them apart
  "br[type='page'] => br",
  "br[type='column'] => br",

  // Show review comments (anchored as superscript references, listed at the end)
  'comment-reference => sup',
];

// ===== IMAGES =====

/** Image types browsers render natively; anything else becomes a placeholder. */
const WEB_IMAGE_TYPES = new Set([
  'image/png',
  'image/jpeg',
  'image/jpg',
  'image/pjpeg',
  'image/gif',
  'image/bmp',
  'image/webp',
  'image/svg+xml',
  'image/avif',
  'image/x-icon',
  'image/vnd.microsoft.icon',
]);

function escapeXml(s: string): string {
  return s.replace(/[&<>"']/g, (c) => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&apos;' })[c] ?? c);
}

/** Small grey SVG box saying why the image is not shown (e.g. "Image not shown (image/x-emf)"). */
function placeholderImage(text: string): string {
  const label = escapeXml(text);
  const svg =
    `<svg xmlns="http://www.w3.org/2000/svg" width="320" height="80" viewBox="0 0 320 80">` +
    `<rect x="0.5" y="0.5" width="319" height="79" fill="#8882" stroke="#888" stroke-dasharray="4 3"/>` +
    `<text x="160" y="45" font-family="sans-serif" font-size="13" fill="#888" text-anchor="middle">${label}</text>` +
    `</svg>`;
  return `data:image/svg+xml;base64,${Buffer.from(svg, 'utf8').toString('base64')}`;
}

/** mammoth's rejection for a linked (not embedded) picture: external file access is off. */
const EXTERNAL_IMAGE_RE = /external image '([^']*)'/;

/**
 * Placeholder + our own warning for an image whose bytes cannot be read: a picture linked
 * to a file or URL instead of stored in the package (never fetched — privacy and local file
 * access), or a broken relationship. Without this mammoth silently drops the image and
 * reports its internal error text.
 */
function unreadableImage(err: unknown, warnings: string[]): { src: string } {
  const message = (err instanceof Error ? err.message : String(err)).trim();
  const linked = EXTERNAL_IMAGE_RE.exec(message);
  if (linked) {
    warnings.push(
      `A linked image (${linked[1]}) is not stored in the document, so it is not shown; a placeholder marks its position.`,
    );
    return { src: placeholderImage('Linked image not shown') };
  }
  // A missing/damaged media part: mammoth's message is internal ("Cannot read properties of null").
  warnings.push('An image could not be read from the document (its data is missing or damaged) and was replaced by a placeholder.');
  return { src: placeholderImage('Image could not be read') };
}

// ===== WARNINGS =====

/**
 * mammoth's own note for image types outside its short list. Always dropped: every image
 * goes through convertImage, which either shows it (WEB_IMAGE_TYPES, e.g. BMP renders
 * fine) or replaces it with a placeholder and adds our own warning.
 */
const UNDISPLAYABLE_IMAGE_RE = /^Image of type .+ is unlikely to display in web browsers$/;

/**
 * Flattens mammoth messages to text, de-duplicated (mammoth repeats e.g. the same
 * unrecognised-style warning for every paragraph), followed by our own warnings.
 */
function collectWarnings(messages: ReadonlyArray<{ type: string; message: string }>, extra: string[]): string[] {
  const seen = new Set<string>();
  const out: string[] = [];
  for (const msg of messages) {
    const text = (msg.type === 'error' ? `Error: ${msg.message}` : msg.message).trim();
    if (UNDISPLAYABLE_IMAGE_RE.test(text)) continue;
    if (text && !seen.has(text)) {
      seen.add(text);
      out.push(text);
    }
  }
  for (const text of extra) {
    if (!seen.has(text)) {
      seen.add(text);
      out.push(text);
    }
  }
  return out;
}

// ===== ERRORS =====

const ZIP_SIGNATURE = [0x50, 0x4b];
const OLE_SIGNATURE = [0xd0, 0xcf, 0x11, 0xe0, 0xa1, 0xb1, 0x1a, 0xe1];

function startsWith(data: Uint8Array, sig: number[]): boolean {
  if (data.length < sig.length) return false;
  return sig.every((b, i) => data[i] === b);
}

/** Up-front check that gives users a clear reason instead of a zip parser error. */
function assertLooksLikeDocx(data: Uint8Array): void {
  if (startsWith(data, OLE_SIGNATURE)) {
    throw new Error(
      'This file is not an Office Open XML (.docx) package. It is either password-protected/encrypted ' +
        'or a legacy Word 97-2003 (.doc) file renamed to .docx. Open it in Word and save it as a .docx document.',
    );
  }
  if (!startsWith(data, ZIP_SIGNATURE)) {
    throw new Error('This file is not a valid .docx document (it is not a ZIP package). It may be corrupted or in a different format.');
  }
}

/** jszip (and the inflate code it uses) on a truncated or damaged package. */
const ZIP_DAMAGED_RE =
  /corrupted zip|central dir|end of data reached|invalid signature|size mismatch|crc32|missing \d+ bytes|is this a zip file|invalid (?:stored block|block type|distance|code|literal)|incorrect header check|unexpected end of (?:file|data)/i;

/**
 * Readable reason for a conversion failure, worded like the non-zip check (assertLooksLikeDocx). The library's own
 * text ("Corrupted zip: can't find end of central directory", "[xmldom warning] unclosed xml attribute") is not
 * repeated here: it stays available as the error's `cause` for the details. Unknown failures keep their text.
 */
function describeFailure(err: unknown): string {
  const raw = (err instanceof Error ? err.message : String(err))
    .replace(/@#\[line:[^\]]*\]/g, '')
    .replace(/\s+/g, ' ')
    .trim();
  if (/encrypted zip/i.test(raw)) {
    return 'This file is not a valid .docx document: its ZIP package is encrypted.';
  }
  if (ZIP_DAMAGED_RE.test(raw)) {
    return 'This file is not a valid .docx document: its ZIP package is damaged (truncated or corrupted), so it cannot be read.';
  }
  if (/word\/document\.xml|main document part|Could not find/i.test(raw)) {
    return 'This file is not a valid .docx document: its ZIP package has no Word document body (it may be another kind of file, such as an .xlsx, renamed to .docx).';
  }
  if (/xmldom|parse error|unclosed|malformed|xml/i.test(raw)) {
    return 'This document could not be read: part of its content is damaged or is not valid Word XML.';
  }
  return `Could not convert the Word document: ${raw || 'Unknown error.'}`;
}

// ===== PUBLIC API =====

/**
 * Converts a .docx file to HTML for the read-only page view. Throws an Error with a
 * user-facing message when the file cannot be read.
 */
export async function renderDocx(data: Uint8Array): Promise<DocxResult> {
  // Word opens a 0-byte .docx as an empty document (e.g. one made with "New > Microsoft Word Document"): an empty
  // page, not an error.
  if (data.length === 0) {
    return { html: '<p class="doc-empty"><em>This document is empty.</em></p>', warnings: [] };
  }
  assertLooksLikeDocx(data);

  const extraWarnings: string[] = [];
  // Loaded with the first Word file: the other formats do not wait for it.
  const { default: mammoth } = await import('mammoth');
  const convertImage = mammoth.images.imgElement(async (image) => {
    const contentType = (image.contentType || '').toLowerCase();
    // Read first: a linked picture fails here whatever its type, and gets the matching message.
    let bytes: Buffer;
    try {
      bytes = await image.readAsBuffer();
    } catch (err) {
      return unreadableImage(err, extraWarnings);
    }
    if (!WEB_IMAGE_TYPES.has(contentType)) {
      extraWarnings.push(`An image of type ${contentType || 'unknown'} cannot be displayed and was replaced by a placeholder.`);
      return { src: placeholderImage(`Image not shown (${contentType || 'unknown format'})`) };
    }
    return { src: `data:${contentType};base64,${bytes.toString('base64')}` };
  });

  let result: Awaited<ReturnType<typeof Mammoth.convertToHtml>>;
  try {
    const buffer = Buffer.from(data.buffer, data.byteOffset, data.byteLength);
    result = await mammoth.convertToHtml(
      { buffer },
      {
        styleMap: STYLE_MAP,
        includeDefaultStyleMap: true,
        // Never honour a style map shipped inside the document (zip part `mammoth/style-map`):
        // it can emit any element/attribute (<style>, remote <img>, spoofed data-href links).
        includeEmbeddedStyleMap: false,
        convertImage,
        ignoreEmptyParagraphs: true,
        externalFileAccess: false,
      },
    );
  } catch (err) {
    throw new Error(describeFailure(err), { cause: err });
  }

  const html = result.value.trim() ? result.value : '<p class="doc-empty"><em>This document has no text content.</em></p>';
  return { html, warnings: collectWarnings(result.messages, extraWarnings) };
}

// ===== EDIT ENGINE =====
//
// Editing of a .docx (0.2.5). `renderDocx` above stays the Preview; this part works on the XML of the file itself.
// Every loaded part is a lossless tree: start tags, end tags and text are kept as written, so writing an untouched tree
// gives the same bytes. An edit replaces a paragraph / row / property element inside its parent (a "splice"); undo puts the
// ORIGINAL objects back. What the engine does not understand stays as it is and is one locked position in the text.
//
// Address: { p, o } = paragraph id (never changes while the file is open) and offset. One text character, tab ('\t'), line
// break ('\v'), picture or locked piece counts 1; bookmarks and comment marks count 0 and are never lost.

import { randomInt } from 'node:crypto';
import { userInfo } from 'node:os';
import { SaxesParser } from 'saxes';
import { EngineRefusal, type EditEngine, type EngineBuild, type EngineContext, type EngineRunOptions, type EngineSnapshot, type EngineStep } from './engine';
import { parseZip, readEntry, writeZip, ZipError, type ZipEntry, type ZipPackage } from './sheet';

// ----- types for the webview -----

export interface DocxPos {
  p: number;
  o: number;
}

/** null = remove the direct setting. Sizes in points, colours 'RRGGBB'. */
export interface DocxFormat {
  bold?: boolean;
  italic?: boolean;
  underline?: boolean;
  strike?: boolean;
  color?: string | null;
  highlight?: string | null;
  size?: number | null;
  font?: string | null;
  vert?: 'super' | 'sub' | null;
}

/** Points; `line` = multiple of single spacing. null = remove the direct setting. */
export interface DocxParaFormat {
  /** 'normal', 'title', 'subtitle', 'heading1'..'heading6', 'quote' or a style id of the document (DocxModel.styles). */
  style?: string;
  align?: 'left' | 'center' | 'right' | 'justify' | null;
  /** 1 = one step in, -1 = one step out (list items change their level). */
  indentBy?: 1 | -1;
  indentLeft?: number | null;
  indentRight?: number | null;
  /** First line; negative = hanging. */
  indentFirst?: number | null;
  before?: number | null;
  after?: number | null;
  line?: number | null;
}

/** Which lines of the selected cells: `inside` = between them, `outside` = around them. */
export type DocxSides = 'all' | 'outside' | 'inside' | 'top' | 'bottom' | 'left' | 'right';
export type DocxCase = 'upper' | 'lower' | 'sentence' | 'title' | 'toggle';

export type DocxOp =
  /** Replaces the range. '\n' starts a new paragraph, '\v' is a line break. The one op for typing, Enter, Backspace, delete, cut and paste. */
  | { kind: 'text'; from: DocxPos; to: DocxPos; text: string; format?: DocxFormat }
  | { kind: 'format'; from: DocxPos; to: DocxPos; set?: DocxFormat; clear?: true }
  | { kind: 'para'; ps: number[]; set: DocxParaFormat }
  | { kind: 'list'; ps: number[]; list: 'bullet' | 'number' | 'none'; start?: 'new' | 'continue' }
  | { kind: 'replaceAll'; find: string; replace: string; matchCase?: boolean; wholeWord?: boolean }
  | { kind: 'tableInsert'; at: DocxPos; rows: number; cols: number }
  | { kind: 'tableEdit'; cell: number; what: 'rowBefore' | 'rowAfter' | 'rowDelete' | 'colBefore' | 'colAfter' | 'colDelete' | 'tableDelete' }
  /** The cells of a selection (DocxState.cells) become one; the content of all of them is kept. */
  | { kind: 'cellMerge'; from: DocxPos; to: DocxPos }
  /** The one (merged) cell of the selection becomes `rows` x `cols` cells; its content stays in the first one. */
  | { kind: 'cellSplit'; from: DocxPos; to: DocxPos; rows: number; cols: number }
  | { kind: 'cellShade'; from: DocxPos; to: DocxPos; fill: string | null }
  /** line null = no line; its size in points, colour null = automatic. */
  | { kind: 'cellBorders'; from: DocxPos; to: DocxPos; sides: DocxSides; line: { size: number; color: string | null } | null }
  /** The format that `read({ kind: 'formatCopy' })` took: `brush` is its answer. `click`: no range was selected, the paragraph gets the paragraph format. */
  | { kind: 'formatPaste'; from: DocxPos; to: DocxPos; brush: number; click?: true }
  | { kind: 'case'; from: DocxPos; to: DocxPos; mode: DocxCase }
  | { kind: 'commentAdd'; from: DocxPos; to: DocxPos; text: string; author: string }
  | { kind: 'commentSet'; id: string; text: string }
  /** With the answers to it. */
  | { kind: 'commentDelete'; id: string }
  /** An answer in the thread of a comment. */
  | { kind: 'commentReply'; id: string; text: string; author: string }
  /** Resolves a thread, or opens it again. */
  | { kind: 'commentDone'; id: string; done: boolean }
  | { kind: 'noteAdd'; at: DocxPos; note: 'footnote' | 'endnote'; text: string }
  /** `id` as in DocxNote. */
  | { kind: 'noteSet'; id: string; text: string }
  | { kind: 'noteDelete'; id: string }
  /** A field that Word keeps up to date: the page number, the number of pages, the date of today. */
  | { kind: 'fieldInsert'; at: DocxPos; field: DocxFieldName }
  | { kind: 'fieldDelete'; at: DocxPos }
  /** The table of contents. `at` counts for insert, and for delete when there are several. */
  | { kind: 'contents'; what: 'insert' | 'update' | 'delete'; at: DocxPos }
  /** Text with its formats, lists and tables in the place of the selection. */
  | { kind: 'paste'; from: DocxPos; to: DocxPos; blocks: DocxPasteBlock[] }
  /** Size in points; without it the picture's own size, at most the text width. */
  | { kind: 'pictureInsert'; at: DocxPos; data: Uint8Array; alt?: string; width?: number; height?: number }
  | { kind: 'pictureSet'; at: DocxPos; data?: Uint8Array; alt?: string; width?: number; height?: number }
  | { kind: 'pictureDelete'; at: DocxPos }
  /** The picture that `read({ kind: 'pictureCopy' })` took: `clip` is its answer. */
  | { kind: 'picturePaste'; at: DocxPos; clip: number }
  /** url null = remove the link. An empty range inside a link means the whole link; elsewhere `text` is inserted. */
  | { kind: 'link'; from: DocxPos; to: DocxPos; url: string | null; text?: string; /** The paragraph to go to, instead of `url`. */ heading?: number }
  /** A name for a place or a range, for links. */
  | { kind: 'bookmarkAdd'; from: DocxPos; to: DocxPos; name: string }
  | { kind: 'bookmarkDelete'; name: string }
  /** Paper and margins of the section at `at`, or of all sections. */
  | { kind: 'pageSetup'; at: DocxPos; all: boolean; set: DocxPageSet }
  | { kind: 'pageBreak'; at: DocxPos }
  | { kind: 'line'; at: DocxPos }
  | { kind: 'headerAdd'; which: 'header' | 'footer' }
  /** One tracked insertion / deletion (`at`), or all of the document. */
  | { kind: 'revision'; what: 'accept' | 'reject'; at?: DocxPos }
  /** The switch of Word itself, saved in the document: with it the edits are marked as changes. */
  | { kind: 'track'; on: boolean };

/** Points. What is missing does not change. `size`: the short and the long side of the paper. */
export interface DocxPageSet {
  size?: [number, number];
  landscape?: boolean;
  top?: number;
  right?: number;
  bottom?: number;
  left?: number;
}

/** The page of the section at the cursor, in points. `reason`: why it cannot be changed here. */
export type DocxPage = { width: number; height: number; top: number; right: number; bottom: number; left: number; section: number; sections: number } | { reason: string };

/** A paragraph or a table. The page must pass `html` through its sanitizer. */
export interface DocxBlock {
  id: number;
  html: string;
}

export interface DocxPart {
  /** 'body' or the part name of a header / footer. */
  part: string;
  kind: 'body' | 'header' | 'footer';
  /** Pages of a header / footer. */
  pages?: 'default' | 'first' | 'even';
  blocks: DocxBlock[];
}

export interface DocxPastePara {
  /** A line break is \v; `url` makes the text a link. */
  runs: { text: string; format?: DocxFormat; url?: string }[];
  style?: string;
  align?: 'left' | 'center' | 'right' | 'justify';
  /** `first`: a new list starts here. */
  list?: { kind: 'bullet' | 'number'; level: number; first?: true };
}

/** `cols` / `rows`: how many of them the cell covers. */
export interface DocxPasteCell {
  paras: DocxPastePara[];
  cols?: number;
  rows?: number;
}

export type DocxPasteBlock = DocxPastePara | { rows: { cells: DocxPasteCell[] }[] };

export type DocxFieldName = 'page' | 'pages' | 'date';

type NoteKind = 'footnote' | 'endnote';

export interface DocxNote {
  id: string;
  n: string;
  kind: 'footnote' | 'endnote';
  text: string;
  /** The paragraph with its mark. */
  p: number;
  /** It holds more than text: its text cannot be changed here. */
  fixed?: true;
}

export interface DocxComment {
  id: string;
  author: string;
  date: string;
  text: string;
  /** The paragraph it belongs to. */
  p?: number;
  /** It answers this comment. */
  replyTo?: string;
  /** It is marked as resolved. */
  done?: true;
  /** It holds more than text (a picture, a mention): its text cannot be changed here. */
  fixed?: true;
}

export interface DocxExtras {
  notes: DocxNote[];
  comments: DocxComment[];
  /** Tracked changes in the document. */
  revisions: number;
  /** Track changes is on: edits are marked as changes. */
  track: boolean;
  /** The document has a table of contents. */
  contents: boolean;
  /** In document order, without the hidden ones of Word. `p`: the paragraph where it starts. */
  bookmarks: { name: string; p: number }[];
  canAdd: ('header' | 'footer')[];
  /** Paragraph styles for the style list: `key` goes into DocxParaFormat.style. */
  styles: { key: string; name: string }[];
}

export interface DocxModel extends DocxExtras {
  parts: DocxPart[];
  /** Notes for the user, e.g. "Track Changes is on". */
  hints: string[];
  /** Page text width in points. */
  textWidth: number;
  /** The name for a new comment: the user of this computer. */
  author: string;
}

export interface DocxChange {
  parts: {
    part: string;
    /** Do this first: remove `remove` top-level blocks at `at`, then insert. */
    splice?: { at: number; remove: number; insert: DocxBlock[] };
    /** Then replace the element with data-b = id (a paragraph anywhere, or a table). */
    set?: DocxBlock[];
  }[];
  /** Headers / footers that came or went: the complete new list. */
  allParts?: DocxPart[];
  extras?: DocxExtras;
  caret?: DocxPos;
}

export interface DocxState {
  bold: boolean | null;
  italic: boolean | null;
  underline: boolean | null;
  strike: boolean | null;
  /** null = mixed, '' = automatic / none. */
  color: string | null;
  highlight: string | null;
  vert: string | null;
  font: string | null;
  size: number | null;
  link: string | null;
  style: string | null;
  align: string | null;
  list: 'bullet' | 'number' | 'none' | null;
  level: number | null;
  indentLeft: number;
  indentRight: number;
  indentFirst: number;
  before: number | null;
  after: number | null;
  line: number | null;
  /** The table cells that the selection covers, always a full block. `rows` / `cols`: its size on the grid of the table. */
  cells: { ids: number[]; rows: number; cols: number; fill: string | null } | null;
}

// ----- lossless xml -----

/** An element. `o` / `c`: start and end tag as written (`c` is '' for `<x/>`); `k`: children, a string is text / comment / PI as written. */
interface XEl {
  n: string;
  o: string;
  k: XNode[];
  c: string;
  id?: number;
}
type XNode = XEl | string;

const W_NS = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
const R_NS = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
const W14_NS = 'http://schemas.microsoft.com/office/word/2010/wordml';
const W15_NS = 'http://schemas.microsoft.com/office/word/2012/wordml';
const REL_NS = 'http://schemas.openxmlformats.org/package/2006/relationships';
const CT_NS = 'http://schemas.openxmlformats.org/package/2006/content-types';
const MAX_XML_DEPTH = 200;
/** For one part, and for all parts that are read together. */
const MAX_XML_CHARS = 64 << 20;
/** Elements of all parts together: about 1 GB of memory at most. */
const MAX_XML_ELEMENTS = 1_000_000;
const XML_BAD_CHARS_RE = /[\x00-\x08\x0c\x0e-\x1f\ufffe\uffff]/g;

const isEl = (node: XNode | undefined): node is XEl => typeof node === 'object';

function xmlTagEnd(xml: string, from: number): number {
  let quote = 0;
  for (let i = from; i < xml.length; i++) {
    const c = xml.charCodeAt(i);
    if (quote) {
      if (c === quote) quote = 0;
    } else if (c === 34 || c === 39) quote = c;
    else if (c === 62) return i;
  }
  throw new Error('unclosed tag');
}

/** Parses a part into a holder element whose tags are empty. The text was checked by checkXml before. */
function parseX(xml: string): XEl {
  const holder: XEl = { n: '', o: '', k: [], c: '' };
  const stack: XEl[] = [holder];
  let at = 0;
  while (at < xml.length) {
    const top = stack[stack.length - 1];
    const lt = xml.indexOf('<', at);
    if (lt < 0) {
      top.k.push(xml.slice(at));
      break;
    }
    if (lt > at) top.k.push(xml.slice(at, lt));
    const next = xml.charCodeAt(lt + 1);
    if (next === 33 || next === 63) {
      const close = xml.startsWith('<!--', lt) ? '-->' : xml.startsWith('<![CDATA[', lt) ? ']]>' : '>';
      const end = xml.indexOf(next === 63 ? '?>' : close, lt + 2) + (next === 63 ? 2 : close.length);
      top.k.push(xml.slice(lt, end));
      at = end;
      continue;
    }
    const end = xmlTagEnd(xml, lt + 1) + 1;
    const tag = xml.slice(lt, end);
    at = end;
    if (next === 47) {
      top.c = tag;
      stack.pop();
      continue;
    }
    const el: XEl = { n: /^<([^\s/>]+)/.exec(tag)![1], o: tag, k: [], c: '' };
    top.k.push(el);
    if (!tag.endsWith('/>')) stack.push(el);
  }
  return holder;
}

function writeX(node: XNode, out: string[]): void {
  if (typeof node === 'string') {
    out.push(node);
    return;
  }
  out.push(node.o);
  for (const kid of node.k) writeX(kid, out);
  out.push(node.c);
}

function xmlOf(...nodes: XNode[]): string {
  const out: string[] = [];
  for (const node of nodes) writeX(node, out);
  return out.join('');
}

/** Well-formed, namespaces declared, no DTD, not too deep. `onTag` may stop it. */
function checkXml(xml: string, name: string, onTag?: () => void): void {
  if (xml.length > MAX_XML_CHARS) throw new Error(`${name} is too large`);
  if (/<!DOCTYPE/i.test(xml.slice(0, 4096))) throw new Error(`${name} has a document type declaration`);
  const parser = new SaxesParser({ xmlns: true });
  let depth = 0;
  parser.on('error', (err) => {
    throw err;
  });
  parser.on('opentag', () => {
    if (++depth > MAX_XML_DEPTH) throw new Error(`${name} is nested too deep`);
    onTag?.();
  });
  parser.on('closetag', () => {
    depth--;
  });
  parser.on('doctype', () => {
    throw new Error(`${name} has a document type declaration`);
  });
  parser.write(xml).close();
}

const escText = (text: string): string => text.replace(/[&<>]/g, (c) => (c === '&' ? '&amp;' : c === '<' ? '&lt;' : '&gt;'));
const escAttr = (text: string): string => escText(text).replace(/"/g, '&quot;').replace(/\t/g, '&#9;').replace(/\n/g, '&#10;').replace(/\r/g, '&#13;');

function unescXml(text: string): string {
  if (!text.includes('&')) return text;
  return text.replace(/&(?:(lt|gt|amp|quot|apos)|#(\d+)|#x([0-9A-Fa-f]+));/g, (_, name, dec, hex) =>
    name ? ({ lt: '<', gt: '>', amp: '&', quot: '"', apos: "'" } as Record<string, string>)[name] : String.fromCodePoint(dec ? Number(dec) : parseInt(hex, 16)),
  );
}

const attrRe = new Map<string, RegExp>();
function attrMatch(tag: string, name: string): RegExpExecArray | null {
  let re = attrRe.get(name);
  if (!re) attrRe.set(name, (re = new RegExp(`\\s${name}\\s*=\\s*(?:"([^"]*)"|'([^']*)')`)));
  return re.exec(tag);
}

function attr(el: XEl | undefined, name: string): string | undefined {
  const m = el && attrMatch(el.o, name);
  return m ? unescXml(m[1] ?? m[2]) : undefined;
}

/** A copy of the element with attributes set (null = removed); the other attributes stay as written. */
function withAttrs(el: XEl, set: Record<string, string | null>): XEl {
  let o = el.o;
  for (const [name, value] of Object.entries(set)) {
    const m = attrMatch(o, name);
    const text = value === null ? '' : ` ${name}="${escAttr(value)}"`;
    if (m) o = o.slice(0, m.index) + text + o.slice(m.index + m[0].length);
    else if (text) o = o.replace(/\s*(\/?>)$/, (_, end: string) => text + end);
  }
  return { ...el, o };
}

/** A new element. */
function mk(n: string, attrs: Record<string, string | number> = {}, kids: XNode[] = []): XEl {
  const a = Object.entries(attrs).map(([k, v]) => ` ${k}="${escAttr(String(v))}"`).join('');
  return kids.length ? { n, o: `<${n}${a}>`, k: kids, c: `</${n}>` } : { n, o: `<${n}${a}/>`, k: [], c: '' };
}

/** A copy of an element with other children (`<x/>` becomes `<x>…</x>` when needed). */
function withKids(el: XEl, k: XNode[]): XEl {
  return el.c || !k.length ? { ...el, k } : { ...el, o: el.o.replace(/\s*\/>$/, '>'), k, c: `</${el.n}>` };
}

const fromXml = (xml: string): XEl => parseX(xml).k.find(isEl)!;
const kid = (el: XEl | undefined, name: string): XEl | undefined => el?.k.find((k): k is XEl => isEl(k) && k.n === name);
const kids = (el: XEl | undefined, name?: string): XEl[] => (el ? el.k.filter((k): k is XEl => isEl(k) && (!name || k.n === name)) : []);
const wval = (el: XEl | undefined, name: string): string | undefined => attr(kid(el, name), 'w:val');

function findEl(el: XEl, test: (e: XEl) => boolean): XEl | undefined {
  for (const k of el.k) {
    if (!isEl(k)) continue;
    const hit = test(k) ? k : findEl(k, test);
    if (hit) return hit;
  }
  return undefined;
}

/** A copy of the tree with `map` applied to every descendant (return the same object = keep it). */
function mapTree(el: XEl, map: (e: XEl) => XEl): XEl {
  let changed = false;
  const k = el.k.map((node) => {
    if (!isEl(node)) return node;
    const next = map(mapTree(node, map));
    if (next !== node) changed = true;
    return next;
  });
  return changed ? { ...el, k } : el;
}

/** On / off property: missing = undefined, `<w:b/>` = true, w:val 0 / false / off = false. */
function onOff(el: XEl | undefined): boolean | undefined {
  if (!el) return undefined;
  const v = attr(el, 'w:val');
  return !(v === '0' || v === 'false' || v === 'off');
}

function int(text: string | undefined): number | undefined {
  const n = text === undefined ? NaN : Number.parseInt(text, 10);
  return Number.isFinite(n) ? n : undefined;
}

// Child order of the property elements (ECMA-376): Word reports a damaged file when some of them are out of order.
const R_ORDER = 'rStyle rFonts b bCs i iCs caps smallCaps strike dstrike outline shadow emboss imprint noProof snapToGrid vanish webHidden color spacing w kern position sz szCs highlight u effect bdr shd fitText vertAlign rtl cs em lang eastAsianLayout specVanish oMath'.split(' ').map((n) => `w:${n}`);
const P_ORDER = 'pStyle keepNext keepLines pageBreakBefore framePr widowControl numPr suppressLineNumbers pBdr shd tabs suppressAutoHyphens kinsoku wordWrap overflowPunct topLinePunct autoSpaceDE autoSpaceDN bidi adjustRightInd snapToGrid spacing ind contextualSpacing mirrorIndents suppressOverlap jc textDirection textAlignment textboxTightWrap outlineLvl divId cnfStyle rPr sectPr pPrChange'.split(' ').map((n) => `w:${n}`);
const SECT_ORDER = 'headerReference footerReference footnotePr endnotePr type pgSz pgMar paperSrc pgBorders lnNumType pgNumType cols formProt vAlign noEndnote titlePg textDirection bidi rtlGutter docGrid printerSettings sectPrChange'.split(' ').map((n) => `w:${n}`);
const TC_ORDER = 'cnfStyle tcW gridSpan hMerge vMerge tcBorders shd noWrap tcMar textDirection tcFitText vAlign hideMark'.split(' ').map((n) => `w:${n}`);
const TR_ORDER = 'cnfStyle divId gridBefore gridAfter wBefore wAfter cantSplit trHeight tblHeader tblCellSpacing jc hidden ins del trPrChange'.split(' ').map((n) => `w:${n}`);

const BORDER_ORDER = 'top start left bottom end right insideH insideV tl2br tr2bl'.split(' ').map((n) => `w:${n}`);

/** Sets (or removes, null) one child of a property element at its place in `order`. */
function setProp(pr: XEl, order: readonly string[], name: string, value: XEl | null): XEl {
  const k = pr.k.filter((node) => !(isEl(node) && node.n === name));
  if (value) {
    const rank = order.indexOf(name);
    let at = 0;
    for (let i = 0; i < k.length; i++) {
      const node = k[i];
      if (!isEl(node)) continue;
      const r = order.indexOf(node.n);
      if (r >= 0 && r < rank) at = i + 1;
    }
    k.splice(at, 0, value);
  }
  return withKids(pr, k);
}

const blocked = (text: string): EngineRefusal => new EngineRefusal('blocked', text);
const invalid = (text = 'FileStudio could not read this change. Nothing was changed.'): EngineRefusal => new EngineRefusal('invalid', text);

// ----- paragraph content -----

/** One `<w:r>` of the file; pieces with the same object are written back into one run. */
interface Run {
  o: string;
  pr?: XEl;
  fresh?: boolean;
}

/** A link or smart tag around runs. `head`: its property children. */
interface Wrap {
  el: XEl;
  head: XNode[];
}

interface ObjInfo {
  kind: 'image' | 'pageBreak' | 'columnBreak' | 'symbol' | 'line' | 'note' | 'field' | 'control' | 'revision' | 'equation' | 'shape' | 'chart' | 'smartArt' | 'object' | 'other';
  /** The user may delete it like a character. */
  free: boolean;
  /** What is shown for it. */
  text: string;
  /** field: target of a HYPERLINK field; revision: 'ins' | 'del' | 'format'; note: 'footnote:3'. */
  info?: string;
  /** A field that can be deleted here. */
  simple?: boolean;
}

/** A piece of a paragraph. `t` = editable text (n missing: written new), `obj` = one locked position, neither = an invisible mark. */
interface Seg {
  w: Wrap[];
  r?: Run;
  n?: XNode[];
  t?: string;
  obj?: ObjInfo;
  /** Pieces inside a locked position (a field over several runs). */
  inner?: Seg[];
}

const NO_WRAP: Wrap[] = [];
const segLen = (s: Seg): number => (s.t !== undefined ? s.t.length : s.obj ? 1 : 0);
const segsLen = (list: readonly Seg[]): number => list.reduce((n, s) => n + segLen(s), 0);
const segsText = (list: readonly Seg[]): string => list.map((s) => s.t ?? (s.obj ? '\ufffc' : '')).join('');

const LOCK_NAME: Record<ObjInfo['kind'], string> = {
  image: 'a picture',
  pageBreak: 'a page break',
  columnBreak: 'a column break',
  symbol: 'a symbol',
  line: 'a line',
  note: 'a footnote or endnote',
  field: 'a field',
  control: 'a content control',
  revision: 'a tracked change',
  equation: 'an equation',
  shape: 'a shape or text box',
  chart: 'a chart',
  smartArt: 'a SmartArt graphic',
  object: 'an embedded object',
  other: 'content that FileStudio cannot edit',
};

/** Text of a w:t element: without xml:space="preserve" Word drops the white space at both ends. */
function wtText(el: XEl): string {
  let text = '';
  for (const k of el.k) if (typeof k === 'string') text += k.startsWith('<![CDATA[') ? k.slice(9, -3) : k.startsWith('<') ? '' : unescXml(k);
  text = text.replace(/[\t\r\n]/g, ' ');
  return attr(el, 'xml:space') === 'preserve' ? text : text.replace(/^ +| +$/g, '');
}

/** All visible text in an element (for locked pieces, notes and comments). */
function plainText(el: XEl): string {
  let out = '';
  const walk = (e: XEl): void => {
    for (const k of kids(e)) {
      if (k.n === 'w:t' || k.n === 'w:delText') out += wtText(k);
      else if (k.n === 'm:t') out += k.k.map((x) => (typeof x === 'string' ? unescXml(x) : '')).join('');
      else if (k.n === 'w:tab') out += '\t';
      else if (k.n === 'w:br' || k.n === 'w:cr') out += ' ';
      else if (k.n === 'w:noBreakHyphen') out += '\u2011';
      else if (k.n === 'w:sym') out += symbolText(k);
      else if (k.n === 'mc:Fallback' || k.n === 'w:instrText') continue;
      else {
        if (k.n === 'w:p' && out && !/\s$/.test(out)) out += ' ';
        walk(k);
      }
    }
  };
  walk(el);
  return out;
}

const SYMBOLS: Record<number, string> = { 0xb7: '\u2022', 0xa7: '\u25aa', 0xd8: '\u27a2', 0xfc: '\u2713', 0xfb: '\u2717', 0xa8: '\u25fb', 0xfe: '\u2611', 0x6f: '\u25a1', 0x71: '\u2751', 0x76: '\u2756', 0xe0: '\u2192', 0xdf: '\u2190', 0x2d: '\u2013', 0x4a: '\u263a', 0x6c: '\u25cf', 0x6e: '\u25a0' };

/** A character of a symbol font (Symbol, Wingdings: U+F0xx) as a normal character. */
function symbolChar(code: number, font: string): string {
  if (code < 0xf000 || code > 0xf0ff) return /wingdings|symbol/i.test(font) ? (SYMBOLS[code & 0xff] ?? '\u25aa') : String.fromCodePoint(code);
  return SYMBOLS[code & 0xff] ?? '\u25aa';
}
function symbolText(el: XEl): string {
  return symbolChar(Number.parseInt(attr(el, 'w:char') ?? '25AA', 16) || 0x25aa, attr(el, 'w:font') ?? '');
}

const MARKS = new Set('w:lastRenderedPageBreak w:commentReference w:annotationRef w:footnoteRef w:endnoteRef w:separator w:continuationSeparator w:bookmarkStart w:bookmarkEnd w:commentRangeStart w:commentRangeEnd w:proofErr w:permStart w:permEnd w:moveFromRangeStart w:moveFromRangeEnd w:moveToRangeStart w:moveToRangeEnd w:customXmlInsRangeStart w:customXmlInsRangeEnd w:customXmlDelRangeStart w:customXmlDelRangeEnd w:customXmlMoveFromRangeStart w:customXmlMoveFromRangeEnd w:customXmlMoveToRangeStart w:customXmlMoveToRangeEnd'.split(' '));

/** A drawing or old VML picture in a run. */
function graphicInfo(el: XEl): ObjInfo {
  if (el.n === 'w:pict') {
    const shape = findEl(el, (e) => attr(e, 'o:hr') !== undefined);
    if (shape) return { kind: 'line', free: true, text: '' };
    if (findEl(el, (e) => e.n === 'v:imagedata') && !findEl(el, (e) => e.n === 'v:textbox')) return { kind: 'image', free: true, text: '', info: 'old' };
    return { kind: 'shape', free: false, text: plainText(el) };
  }
  const uri = attr(findEl(el, (e) => e.n === 'a:graphicData'), 'uri') ?? '';
  if (uri.endsWith('/picture')) return { kind: 'image', free: true, text: '' };
  if (uri.endsWith('/chart') || uri.endsWith('/chartex')) return { kind: 'chart', free: false, text: '' };
  if (uri.endsWith('/diagram')) return { kind: 'smartArt', free: false, text: '' };
  return { kind: 'shape', free: false, text: plainText(el) };
}

/** Splits a paragraph into pieces. `track`: inserted text and text with a changed format is normal text, only deleted text is one locked position. */
function readSegs(p: XEl, track = false): Seg[] {
  const out: Seg[] = [];
  const run = (el: XEl, w: Wrap[]): void => {
    const pr = kid(el, 'w:rPr');
    const r: Run = { o: el.c ? el.o : el.o.replace(/\s*\/>$/, '>'), pr };
    if (kid(pr, 'w:rPrChange') && !track) {
      out.push({ w, r, n: el.k.filter((k) => k !== pr), obj: { kind: 'revision', free: false, text: plainText(el), info: 'format' } });
      return;
    }
    if (el.k.length === (pr ? 1 : 0)) out.push({ w, r, n: [] });
    for (const k of el.k) {
      if (k === pr) continue;
      const seg: Seg = { w, r, n: [k] };
      out.push(seg);
      if (!isEl(k)) continue;
      if (k.n === 'w:t') seg.t = wtText(k);
      else if (k.n === 'w:tab') seg.t = '\t';
      else if (k.n === 'w:cr') seg.t = '\v';
      else if (k.n === 'w:br') {
        const type = attr(k, 'w:type');
        if (type === 'page' || type === 'column') seg.obj = { kind: type === 'page' ? 'pageBreak' : 'columnBreak', free: true, text: '' };
        else seg.t = '\v';
      } else if (k.n === 'w:noBreakHyphen') seg.t = '\u2011';
      else if (k.n === 'w:softHyphen') seg.t = '\u00ad';
      else if (k.n === 'w:sym') seg.obj = { kind: 'symbol', free: true, text: symbolText(k) };
      else if (k.n === 'w:ptab') seg.obj = { kind: 'other', free: true, text: '\t' };
      else if (k.n === 'w:footnoteReference' || k.n === 'w:endnoteReference') {
        const kind = k.n === 'w:footnoteReference' ? 'footnote' : 'endnote';
        seg.obj = { kind: 'note', free: false, text: '', info: `${kind}:${attr(k, 'w:id')}` };
      } else if (k.n === 'w:drawing' || k.n === 'w:pict') seg.obj = graphicInfo(k);
      else if (k.n === 'w:object') seg.obj = { kind: 'object', free: false, text: '' };
      else if (k.n === 'mc:AlternateContent') {
        const drawing = findEl(k, (e) => e.n === 'w:drawing');
        const info = drawing && graphicInfo(drawing);
        seg.obj = info && info.kind !== 'image' ? info : { kind: 'shape', free: false, text: plainText(k) };
      } else if (/^w:(pgNum|dayLong|dayShort|monthLong|monthShort|yearLong|yearShort)$/.test(k.n)) seg.obj = { kind: 'field', free: false, text: '#' };
      else if (!MARKS.has(k.n) && k.n !== 'w:fldChar' && k.n !== 'w:instrText') seg.obj = { kind: 'other', free: false, text: plainText(k) };
    }
  };
  const walk = (nodes: XNode[], w: Wrap[]): void => {
    for (const k of nodes) {
      if (!isEl(k)) out.push({ w, n: [k] });
      else if (k.n === 'w:pPr' || k.n === 'w:smartTagPr' || k.n === 'w:customXmlPr') continue;
      else if (k.n === 'w:r') run(k, w);
      else if (k.n === 'w:hyperlink' || k.n === 'w:smartTag' || k.n === 'w:customXml') {
        walk(k.k, [...w, { el: k, head: k.k.filter((x) => isEl(x) && /Pr$/.test(x.n) && k.n !== 'w:hyperlink') }]);
      } else if (track && k.n === 'w:ins') walk(k.k, [...w, { el: k, head: [] }]);
      else if (MARKS.has(k.n)) out.push({ w, n: [k] });
      else {
        const seg: Seg = { w, n: [k] };
        out.push(seg);
        if (k.n === 'w:ins' || k.n === 'w:moveTo') seg.obj = { kind: 'revision', free: false, text: plainText(k), info: 'ins' };
        else if (k.n === 'w:del' || k.n === 'w:moveFrom') seg.obj = { kind: 'revision', free: false, text: plainText(k), info: 'del' };
        else if (k.n === 'w:sdt') seg.obj = { kind: 'control', free: false, text: plainText(k) };
        else if (k.n === 'w:fldSimple') seg.obj = { kind: 'field', free: false, text: plainText(k), info: fieldLink(attr(k, 'w:instr') ?? ''), simple: SIMPLE_FIELD_RE.test(attr(k, 'w:instr') ?? '') };
        else if (k.n === 'm:oMath' || k.n === 'm:oMathPara') seg.obj = { kind: 'equation', free: false, text: plainText(k) };
        else seg.obj = { kind: 'other', free: false, text: plainText(k) };
      }
    }
  };
  walk(p.k, NO_WRAP);
  return joinFields(out);
}

/** Fields that are only a value of the document or the day. */
const SIMPLE_FIELD_RE = /^\s*(PAGE|NUMPAGES|SECTIONPAGES|SECTION|DATE|TIME)(\s|$)/i;
const fieldLink = (instr: string): string | undefined => /^\s*HYPERLINK\s+(?:\\l\s+"([^"]*)"|"([^"]*)")/i.exec(instr)?.slice(1).map((s, i) => s && (i ? s : `#${s}`)).find(Boolean) || undefined;

const fieldChar = (s: Seg): string | undefined => {
  const node = s.n?.length === 1 ? s.n[0] : undefined;
  return isEl(node) && node.n === 'w:fldChar' ? attr(node, 'w:fldCharType') : undefined;
};

/** A complete field (begin … separate … end) becomes one locked position. */
function joinFields(list: Seg[]): Seg[] {
  if (!list.some((s) => fieldChar(s) === 'begin')) return list;
  const out: Seg[] = [];
  for (let i = 0; i < list.length; i++) {
    if (fieldChar(list[i]) !== 'begin') {
      out.push(list[i]);
      continue;
    }
    let depth = 0;
    let end = i;
    let shown = false;
    let instr = '';
    let text = '';
    for (; end < list.length; end++) {
      const type = fieldChar(list[end]);
      if (type === 'begin') depth++;
      else if (type === 'end' && --depth === 0) break;
      else if (type === 'separate' && depth === 1) shown = true;
      else if (shown) text += list[end].t ?? list[end].obj?.text ?? '';
      else for (const n of list[end].n ?? []) if (isEl(n) && n.n === 'w:instrText') instr += n.k.map((x) => (typeof x === 'string' ? unescXml(x) : '')).join('');
    }
    if (end === list.length) return list; // it ends in another paragraph: the whole paragraph is locked (fieldBalance)
    const inner = list.slice(i, end + 1);
    // (with Track changes a field can stand in one insertion)
    const w = inner[0].w.filter((x) => x.el.n === 'w:ins' && inner.every((s) => s.w.includes(x)));
    out.push({ w, inner, obj: { kind: 'field', free: false, text: text.replace(/\v/g, ' '), info: fieldLink(instr), simple: SIMPLE_FIELD_RE.test(instr) } });
    i = end;
  }
  return out;
}

/** How many fields a paragraph opens (+) or closes (-) beyond itself: [lowest level, level at the end]. */
function fieldBalance(p: XEl): [number, number] {
  let low = 0;
  let level = 0;
  const walk = (el: XEl): void => {
    for (const k of kids(el)) {
      if (k.n === 'w:fldChar') {
        const type = attr(k, 'w:fldCharType');
        if (type === 'begin') level++;
        else if (type === 'end') low = Math.min(low, --level);
      } else if (k.n !== 'w:drawing' && k.n !== 'w:pict' && k.n !== 'mc:AlternateContent') walk(k);
    }
  };
  walk(p);
  return [low, level];
}

/** New text as run content. */
function textNodes(text: string): XNode[] {
  const out: XNode[] = [];
  for (const part of text.split(/([\t\v\u2011\u00ad])/)) {
    if (!part) continue;
    if (part === '\t') out.push(mk('w:tab'));
    else if (part === '\v') out.push(mk('w:br'));
    else if (part === '\u2011') out.push(mk('w:noBreakHyphen'));
    else if (part === '\u00ad') out.push(mk('w:softHyphen'));
    else out.push(mk('w:t', /^\s|\s$/.test(part) ? { 'xml:space': 'preserve' } : {}, [escText(part)]));
  }
  return out;
}

const sameRunLook = (a: Run, b: Run): boolean => a === b || ((a.fresh || b.fresh) === true && runKey(a) === runKey(b));
const runKey = (r: Run): string => (r.pr ? xmlOf(...r.pr.k) : '');
const isLink = (w: Wrap): boolean => w.el.n === 'w:hyperlink';
/** A locked piece with a link of its own. (A text box may hold one in a link.) */
const holdsLink = (s: Seg): boolean => {
  const has = (e: XEl): boolean => e.n === 'w:hyperlink' || (!/^(w:(drawing|pict|object)|mc:AlternateContent)$/.test(e.n) && kids(e).some(has));
  return Boolean(s.obj && !s.inner && s.n?.some((n) => isEl(n) && has(n))) || (s.obj?.kind === 'field' && s.obj.info !== undefined);
};
const sameWraps = (a: Wrap[], b: Wrap[]): boolean => a.length === b.length && a.every((w, i) => w === b[i]);

/** Turns pieces back into the children of a paragraph (without w:pPr). Untouched pieces are written as they were. */
function writeSegs(list: readonly Seg[]): XNode[] {
  const flat: Seg[] = [];
  const add = (s: Seg): void => {
    if (s.inner) return s.inner.forEach(add);
    const last = flat[flat.length - 1];
    const plain = (x: Seg): boolean => x.t !== undefined && (!x.n || (x.n.length === 1 && isEl(x.n[0]) && x.n[0].n === 'w:t'));
    if (last?.r && s.r && last.t !== undefined && s.t !== undefined && sameWraps(last.w, s.w) && sameRunLook(last.r, s.r)) {
      if (plain(last) && plain(s) && (!last.n || !s.n || last.r !== s.r)) {
        flat[flat.length - 1] = { w: last.w, r: last.r === s.r ? last.r : { ...last.r, fresh: true }, t: last.t + s.t };
        return;
      }
      if (last.r !== s.r) s = { ...s, r: last.r };
    }
    flat.push(s);
  };
  list.forEach(add);
  const build = (part: Seg[], depth: number): XNode[] => {
    const out: XNode[] = [];
    for (let i = 0; i < part.length; ) {
      const s = part[i];
      let j = i + 1;
      const wrap = s.w[depth];
      if (wrap) {
        while (j < part.length && part[j].w[depth] === wrap) j++;
        out.push(withKids(wrap.el, [...wrap.head, ...build(part.slice(i, j), depth + 1)]));
      } else if (s.r) {
        while (j < part.length && !part[j].w[depth] && part[j].r === s.r) j++;
        const k: XNode[] = s.r.pr ? [s.r.pr] : [];
        for (const x of part.slice(i, j)) k.push(...(x.n ?? textNodes(x.t!)));
        out.push({ n: 'w:r', o: s.r.o, k, c: '</w:r>' });
      } else out.push(...(s.n ?? []));
      i = j;
    }
    return out;
  };
  return build(flat, 0);
}

/** Cuts the pieces at an offset. Marks exactly there: all to one side, or 'ends' = end marks left and start marks right. */
function splitSegs(list: readonly Seg[], o: number, marks: 'left' | 'right' | 'ends'): [Seg[], Seg[]] {
  const left: Seg[] = [];
  const right: Seg[] = [];
  let at = 0;
  let toRight = marks === 'right';
  for (const s of list) {
    const len = segLen(s);
    if (at > o || (at === o && len > 0) || (at === o && right.length)) right.push(s);
    else if (at === o) {
      if (marks === 'ends' && isEl(s.n?.[0]) && /Start$/.test(s.n[0].n)) toRight = true;
      // An empty text piece or a mark that directly follows text of the same run stays where the text is.
      (toRight ? right : left).push(s);
    } else if (at + len <= o) left.push(s);
    else {
      const cut = o - at;
      const t = s.t!;
      if (/[\ud800-\udbff]/.test(t[cut - 1]) && /[\udc00-\udfff]/.test(t[cut] ?? '')) throw invalid();
      left.push({ w: s.w, r: s.r, t: t.slice(0, cut) });
      right.push({ w: s.w, r: s.r, t: t.slice(cut) });
    }
    at += len;
  }
  return [left, right];
}

// ----- formats and styles -----

/** Run formatting that FileStudio reads. A missing key = not set at this level. */
interface RunLook {
  b?: boolean;
  i?: boolean;
  strike?: boolean;
  u?: boolean;
  caps?: boolean;
  smallCaps?: boolean;
  vanish?: boolean;
  color?: string;
  hl?: string;
  size?: number;
  font?: string;
  /** The font of Chinese, Japanese and Korean letters. '' = the one of the theme, not known. */
  asian?: string;
  vert?: 'super' | 'sub' | '';
}

interface ParaLook {
  jc?: string;
  left?: number;
  right?: number;
  first?: number;
  before?: number;
  after?: number;
  line?: number;
  bidi?: boolean;
  numId?: string;
  lvl?: number;
}

interface DocStyle {
  id: string;
  name: string;
  type: string;
  isDefault: boolean;
  basedOn?: string;
  next?: string;
  hidden: boolean;
  outline?: string;
  run: RunLook;
  para: ParaLook;
  /** A table style: its own element. */
  table?: XEl;
}

/** What a table style says for all cells (''), or for a part of the table like 'firstRow'. The lines of the base style come last. */
interface TablePart {
  fill?: string;
  lines: XEl[];
  run: RunLook;
}

interface TableStyle {
  parts: Map<string, TablePart>;
  /** How many rows / columns a band has. */
  bands: [number, number];
}

/** The parts of a table style, the strongest first (as Word shows them; the order in the standard is another one). */
const TABLE_PARTS = ['nwCell', 'neCell', 'swCell', 'seCell', 'firstRow', 'lastRow', 'firstCol', 'lastCol', 'band1Vert', 'band2Vert', 'band1Horz', 'band2Horz', ''];

const HIGHLIGHTS: Record<string, string> = {
  yellow: '#ffff00', green: '#00ff00', cyan: '#00ffff', magenta: '#ff00ff', blue: '#0000ff', red: '#ff0000', darkBlue: '#000080', darkCyan: '#008080',
  darkGreen: '#008000', darkMagenta: '#800080', darkRed: '#800000', darkYellow: '#808000', darkGray: '#808080', lightGray: '#c0c0c0', black: '#000000', white: '#ffffff',
};

const runLooks = new WeakMap<XEl, RunLook>();
/** Letters for which Word uses the font in w:eastAsia. */
const ASIAN = '\\u1100-\\u11ff\\u2e80-\\u9fff\\ua960-\\ua97f\\uac00-\\ud7ff\\uf900-\\ufaff\\ufe30-\\ufe4f\\uff00-\\uffef\\u{20000}-\\u{3ffff}';
const ASIAN_RE = new RegExp(`[${ASIAN}]`, 'u');
const NOT_ASIAN_RE = new RegExp(`[^\\s${ASIAN}]`, 'u');

function readRunLook(pr: XEl | undefined, fonts: { major?: string; minor?: string }): RunLook {
  if (!pr) return {};
  const cached = runLooks.get(pr);
  if (cached) return cached;
  const look: RunLook = {};
  const set = <K extends keyof RunLook>(key: K, value: RunLook[K] | undefined): void => {
    if (value !== undefined) look[key] = value;
  };
  set('b', onOff(kid(pr, 'w:b')));
  set('i', onOff(kid(pr, 'w:i')));
  set('strike', onOff(kid(pr, 'w:strike')) ?? onOff(kid(pr, 'w:dstrike')));
  set('caps', onOff(kid(pr, 'w:caps')));
  set('smallCaps', onOff(kid(pr, 'w:smallCaps')));
  set('vanish', onOff(kid(pr, 'w:vanish')));
  const u = kid(pr, 'w:u');
  if (u) look.u = (attr(u, 'w:val') ?? 'none') !== 'none';
  const color = wval(pr, 'w:color');
  if (color !== undefined) look.color = /^[0-9a-f]{6}$/i.test(color) ? color.toUpperCase() : '';
  const hl = wval(pr, 'w:highlight');
  if (hl !== undefined) look.hl = hl in HIGHLIGHTS ? hl : '';
  const size = int(wval(pr, 'w:sz'));
  if (size) look.size = size / 2;
  const rf = kid(pr, 'w:rFonts');
  const theme = attr(rf, 'w:asciiTheme');
  set('font', (theme ? (/^major/.test(theme) ? fonts.major : fonts.minor) : undefined) ?? attr(rf, 'w:ascii') ?? attr(rf, 'w:hAnsi'));
  set('asian', attr(rf, 'w:eastAsiaTheme') ? '' : attr(rf, 'w:eastAsia'));
  const vert = wval(pr, 'w:vertAlign');
  if (vert !== undefined) look.vert = vert === 'superscript' ? 'super' : vert === 'subscript' ? 'sub' : '';
  runLooks.set(pr, look);
  return look;
}

function readParaLook(pr: XEl | undefined): ParaLook {
  const look: ParaLook = {};
  if (!pr) return look;
  const pt = (v: string | undefined): number | undefined => {
    const n = int(v);
    return n === undefined ? undefined : n / 20;
  };
  const jc = wval(pr, 'w:jc');
  if (jc) look.jc = jc;
  const ind = kid(pr, 'w:ind');
  const hanging = pt(attr(ind, 'w:hanging'));
  const put = (key: 'left' | 'right' | 'first' | 'before' | 'after' | 'line', v: number | undefined): void => {
    if (v !== undefined) look[key] = v;
  };
  put('left', pt(attr(ind, 'w:start') ?? attr(ind, 'w:left')));
  put('right', pt(attr(ind, 'w:end') ?? attr(ind, 'w:right')));
  put('first', hanging !== undefined ? -hanging : pt(attr(ind, 'w:firstLine')));
  const sp = kid(pr, 'w:spacing');
  put('before', pt(attr(sp, 'w:before')));
  put('after', pt(attr(sp, 'w:after')));
  const line = int(attr(sp, 'w:line'));
  if (line && !['exact', 'atLeast'].includes(attr(sp, 'w:lineRule') ?? 'auto')) look.line = line / 240;
  const bidi = onOff(kid(pr, 'w:bidi'));
  if (bidi !== undefined) look.bidi = bidi;
  const num = kid(pr, 'w:numPr');
  if (num) {
    const id = wval(num, 'w:numId');
    if (id !== undefined) look.numId = id;
    const lvl = int(wval(num, 'w:ilvl'));
    if (lvl !== undefined) look.lvl = Math.min(8, Math.max(0, lvl));
  }
  return look;
}

/** Toggles (bold, italic, …) of a paragraph style and a character style cancel each other out; everything else is replaced. */
function overLook(base: RunLook, char: RunLook): RunLook {
  const out: RunLook = { ...base, ...char };
  for (const key of ['b', 'i', 'strike', 'caps', 'smallCaps', 'vanish'] as const) if (char[key] !== undefined) out[key] = Boolean(base[key]) !== char[key];
  return out;
}

class DocStyles {
  readonly byId = new Map<string, DocStyle>();
  private readonly looks = new Map<string, { run: RunLook; para: ParaLook }>();
  private readonly tables = new Map<string | undefined, TableStyle>();
  readonly defaults: { run: RunLook; para: ParaLook } = { run: {}, para: {} };
  defaultPara?: DocStyle;

  constructor(root: XEl | undefined, readonly fonts: { major?: string; minor?: string }) {
    const dd = kid(root, 'w:docDefaults');
    this.defaults.run = readRunLook(kid(kid(dd, 'w:rPrDefault'), 'w:rPr'), fonts);
    this.defaults.para = readParaLook(kid(kid(dd, 'w:pPrDefault'), 'w:pPr'));
    for (const s of kids(root, 'w:style')) {
      const id = attr(s, 'w:styleId');
      if (!id || this.byId.has(id)) continue;
      const isDefault = ['1', 'true', 'on'].includes(attr(s, 'w:default') ?? '');
      const style: DocStyle = {
        id,
        name: wval(s, 'w:name') ?? id,
        type: attr(s, 'w:type') ?? 'paragraph',
        isDefault,
        basedOn: wval(s, 'w:basedOn'),
        next: wval(s, 'w:next'),
        hidden: Boolean(onOff(kid(s, 'w:hidden')) || onOff(kid(s, 'w:semiHidden'))),
        outline: wval(kid(s, 'w:pPr'), 'w:outlineLvl'),
        run: readRunLook(kid(s, 'w:rPr'), fonts),
        para: readParaLook(kid(s, 'w:pPr')),
        ...(attr(s, 'w:type') === 'table' ? { table: s } : {}),
      };
      this.byId.set(id, style);
      if (isDefault && style.type === 'paragraph') this.defaultPara = style;
    }
  }

  /** The style with its base styles (without the document defaults). */
  look(id: string | undefined): { run: RunLook; para: ParaLook } {
    if (id === undefined) return { run: {}, para: {} };
    const cached = this.looks.get(id);
    if (cached) return cached;
    const chain: DocStyle[] = [];
    for (let s = this.byId.get(id); s && !chain.includes(s); s = s.basedOn ? this.byId.get(s.basedOn) : undefined) chain.unshift(s);
    const out = { run: Object.assign({}, ...chain.map((s) => s.run)) as RunLook, para: Object.assign({}, ...chain.map((s) => s.para)) as ParaLook };
    this.looks.set(id, out);
    return out;
  }

  byName(name: string, type = 'paragraph'): DocStyle | undefined {
    const want = name.toLowerCase();
    for (const s of this.byId.values()) if (s.type === type && s.name.toLowerCase() === want) return s;
    return undefined;
  }

  /** A table style with its base styles. */
  table(id: string | undefined): TableStyle {
    const cached = this.tables.get(id);
    if (cached) return cached;
    const chain: DocStyle[] = [];
    const first = id === undefined ? [...this.byId.values()].find((s) => s.type === 'table' && s.isDefault) : this.byId.get(id);
    for (let s = first; s && !chain.includes(s); s = s.basedOn ? this.byId.get(s.basedOn) : undefined) chain.push(s);
    const out: TableStyle = { parts: new Map(), bands: [1, 1] };
    const band = (name: string): number => Math.max(1, chain.map((s) => int(wval(kid(s.table, 'w:tblPr'), name))).find((n) => n !== undefined) ?? 1);
    out.bands = [band('w:tblStyleRowBandSize'), band('w:tblStyleColBandSize')];
    for (const { table } of chain) {
      for (const el of table ? [table, ...kids(table, 'w:tblStylePr')] : []) {
        const name = el === table ? '' : (attr(el, 'w:type') ?? '').replace('wholeTable', '');
        const part = out.parts.get(name) ?? { lines: [], run: {} };
        const tcPr = kid(el, 'w:tcPr');
        part.fill ??= kid(tcPr, 'w:shd') && fillOf(el);
        for (const lines of [kid(tcPr, 'w:tcBorders'), kid(kid(el, 'w:tblPr'), 'w:tblBorders')]) if (lines) part.lines.push(lines);
        const { b, i, color, caps, smallCaps } = readRunLook(kid(el, 'w:rPr'), this.fonts);
        part.run = { ...Object.fromEntries(Object.entries({ b, i, color, caps, smallCaps }).filter(([, v]) => v !== undefined)), ...part.run };
        out.parts.set(name, part);
      }
    }
    this.tables.set(id, out);
    return out;
  }

  /** The look of a run before its direct formatting. `table`: what the table style says for its cell. */
  under(paraStyle: string | undefined, charStyle: string | undefined, table?: RunLook): RunLook {
    const own = this.look(paraStyle ?? this.defaultPara?.id).run;
    const para: RunLook = table ? overLook({ ...this.defaults.run, ...table }, own) : { ...this.defaults.run, ...own };
    return charStyle ? overLook(para, this.look(charStyle).run) : para;
  }
}

/** Changes the direct formatting of a run. `under` = what its styles give without it; `inTable`: a table style may add more (it is not read). */
function formatRun(pr: XEl | undefined, set: DocxFormat, under: RunLook, text: string, inTable: boolean): XEl | undefined {
  let out = pr ?? mk('w:rPr');
  const put = (name: string, el: XEl | null): void => {
    out = setProp(out, R_ORDER, name, el);
  };
  const toggle = (names: string[], on: boolean | undefined, below: boolean | undefined): void => {
    if (on === undefined) return;
    for (const n of names) put(n, on === Boolean(below) && !(inTable && !on) ? null : on ? mk(n) : mk(n, { 'w:val': '0' }));
  };
  toggle(['w:b', 'w:bCs'], set.bold, under.b);
  toggle(['w:i', 'w:iCs'], set.italic, under.i);
  if (set.strike !== undefined) {
    put('w:dstrike', null);
    toggle(['w:strike'], set.strike, under.strike);
  }
  const line = wval(out, 'w:u');
  if (set.underline !== undefined && set.underline !== (line === undefined ? Boolean(under.u) : line !== 'none')) {
    put('w:u', set.underline ? mk('w:u', { 'w:val': 'single' }) : under.u ? mk('w:u', { 'w:val': 'none' }) : null);
  }
  if (set.color !== undefined) put('w:color', set.color === null ? null : mk('w:color', { 'w:val': set.color }));
  if (set.highlight !== undefined) put('w:highlight', set.highlight === null ? null : mk('w:highlight', { 'w:val': set.highlight }));
  if (set.size !== undefined) for (const n of ['w:sz', 'w:szCs']) put(n, set.size === null ? null : mk(n, { 'w:val': Math.round(set.size * 2) }));
  if (set.vert !== undefined) put('w:vertAlign', set.vert ? mk('w:vertAlign', { 'w:val': `${set.vert}script` }) : under.vert ? mk('w:vertAlign', { 'w:val': 'baseline' }) : null);
  if (set.font !== undefined) {
    const old = kid(out, 'w:rFonts') ?? mk('w:rFonts');
    const f = set.font;
    const next = withAttrs(old, { 'w:ascii': f, 'w:hAnsi': f, 'w:cs': f, 'w:asciiTheme': null, 'w:hAnsiTheme': null, 'w:cstheme': null, 'w:hint': null, ...(ASIAN_RE.test(text) ? { 'w:eastAsia': f, 'w:eastAsiaTheme': null } : {}) });
    put('w:rFonts', /\sw:/.test(next.o) ? next : null);
  }
  return out.k.length ? out : undefined;
}

/** "Clear format": only what is not formatting stays (language, direction, spelling flag; the character style of a link). */
function clearRun(pr: XEl | undefined, inLink: boolean): XEl | undefined {
  if (!pr) return undefined;
  const keep = new Set(['w:lang', 'w:rtl', 'w:cs', 'w:noProof', ...(inLink ? ['w:rStyle'] : [])]);
  const k = pr.k.filter((n) => isEl(n) && keep.has(n.n));
  return k.length ? withKids(pr, k) : undefined;
}

// ----- numbering -----

interface ListLevel {
  fmt: string;
  text: string;
  start: number;
  restart?: number;
  legal: boolean;
  style?: string;
  font: string;
  left?: number;
}

interface ListNum {
  abs: string;
  levels: (ListLevel | undefined)[];
  /** Levels that start again when this list is met for the first time. */
  restarts: Map<number, number>;
}

function readLevel(el: XEl): ListLevel {
  const ind = readParaLook(kid(el, 'w:pPr'));
  return {
    fmt: wval(el, 'w:numFmt') ?? 'decimal',
    text: wval(el, 'w:lvlText') ?? '',
    start: int(wval(el, 'w:start')) ?? 0,
    restart: int(wval(el, 'w:lvlRestart')),
    legal: onOff(kid(el, 'w:isLgl')) ?? false,
    style: wval(el, 'w:pStyle'),
    font: attr(kid(kid(el, 'w:rPr'), 'w:rFonts'), 'w:ascii') ?? '',
    left: ind.left,
  };
}

function readNumbering(root: XEl | undefined, styles: DocStyles): Map<string, ListNum> {
  const abstracts = new Map(kids(root, 'w:abstractNum').map((a) => [attr(a, 'w:abstractNumId') ?? '', a]));
  const nums = kids(root, 'w:num');
  const absOf = (numId: string | undefined): string | undefined => wval(nums.find((n) => attr(n, 'w:numId') === numId), 'w:abstractNumId');
  const out = new Map<string, ListNum>();
  for (const num of nums) {
    const id = attr(num, 'w:numId');
    let abs = wval(num, 'w:abstractNumId') ?? '';
    const link = wval(abstracts.get(abs), 'w:numStyleLink');
    if (link) abs = absOf(styles.look(link).para.numId) ?? abs;
    const levels: (ListLevel | undefined)[] = [];
    for (const lvl of kids(abstracts.get(abs), 'w:lvl')) levels[int(attr(lvl, 'w:ilvl')) ?? 0] = readLevel(lvl);
    const restarts = new Map<number, number>();
    for (const o of kids(num, 'w:lvlOverride')) {
      const i = int(attr(o, 'w:ilvl')) ?? 0;
      const own = kid(o, 'w:lvl');
      if (own) levels[i] = readLevel(own);
      const start = int(wval(o, 'w:startOverride'));
      if (start !== undefined) restarts.set(i, start);
    }
    if (id) out.set(id, { abs, levels, restarts });
  }
  return out;
}

function listNumber(n: number, fmt: string): string {
  if (/^(lower|upper)Letter$/.test(fmt) && n > 0) {
    const text = String.fromCharCode(97 + ((n - 1) % 26)).repeat(Math.min(20, Math.floor((n - 1) / 26) + 1));
    return fmt === 'upperLetter' ? text.toUpperCase() : text;
  }
  if (/^(lower|upper)Roman$/.test(fmt) && n > 0 && n < 4000) {
    let text = '';
    for (const [v, s] of [[1000, 'm'], [900, 'cm'], [500, 'd'], [400, 'cd'], [100, 'c'], [90, 'xc'], [50, 'l'], [40, 'xl'], [10, 'x'], [9, 'ix'], [5, 'v'], [4, 'iv'], [1, 'i']] as const) {
      for (; n >= v; n -= v) text += s;
    }
    return fmt === 'upperRoman' ? text.toUpperCase() : text;
  }
  if (fmt === 'none') return '';
  return fmt === 'decimalZero' && n < 10 ? `0${n}` : String(n);
}

/** Counts list paragraphs in document order. */
class ListCounter {
  private readonly counts = new Map<string, number[]>();
  private readonly met = new Set<string>();

  label(numId: string, num: ListNum, lvl: number): string {
    let c = this.counts.get(num.abs);
    if (!c) this.counts.set(num.abs, (c = []));
    const from = (i: number): number => num.restarts.get(i) ?? num.levels[i]?.start ?? 1;
    if (!this.met.has(numId)) {
      this.met.add(numId);
      for (const i of num.restarts.keys()) delete c[i];
    }
    for (let i = 0; i < lvl; i++) c[i] ??= from(i); // (Word counts a skipped level as used)
    c[lvl] = c[lvl] === undefined ? from(lvl) : c[lvl] + 1;
    for (let i = lvl + 1; i < 9; i++) if (num.levels[i]?.restart !== 0) delete c[i];
    const level = num.levels[lvl];
    if (!level) return '';
    if (level.fmt === 'bullet') return Array.from(level.text, (ch) => (ch === 'o' && /courier/i.test(level.font) ? '\u25e6' : symbolChar(ch.codePointAt(0)!, level.font))).join('');
    return level.text.replace(/%([1-9])/g, (_, d: string) => {
      const i = Number(d) - 1;
      return listNumber(c![i] ?? from(i), level.legal ? 'decimal' : (num.levels[i]?.fmt ?? 'decimal'));
    });
  }
}

const BULLETS: [string, string][] = [['\uf0b7', 'Symbol'], ['o', 'Courier New'], ['\uf0a7', 'Wingdings']];

/** A new list definition with 9 levels, as Word makes it. */
function newAbstract(id: number, kind: 'bullet' | 'number'): XEl {
  const levels = Array.from({ length: 9 }, (_, i) => {
    const [text, font] = BULLETS[i % 3];
    const ind = `<w:pPr><w:ind w:left="${720 * (i + 1)}" w:hanging="360"/></w:pPr>`;
    return kind === 'bullet'
      ? `<w:lvl w:ilvl="${i}"><w:start w:val="1"/><w:numFmt w:val="bullet"/><w:lvlText w:val="${text}"/><w:lvlJc w:val="left"/>${ind}<w:rPr><w:rFonts w:ascii="${font}" w:hAnsi="${font}"${font === 'Courier New' ? ' w:cs="Courier New"' : ''} w:hint="default"/></w:rPr></w:lvl>`
      : `<w:lvl w:ilvl="${i}"><w:start w:val="1"/><w:numFmt w:val="${['decimal', 'lowerLetter', 'lowerRoman'][i % 3]}"/><w:lvlText w:val="%${i + 1}."/><w:lvlJc w:val="left"/>${ind}</w:lvl>`;
  });
  return fromXml(`<w:abstractNum w:abstractNumId="${id}"><w:multiLevelType w:val="hybridMultilevel"/>${levels.join('')}</w:abstractNum>`);
}

// ----- built-in styles -----

const HEADING_LOOK = [[32, 360, 80], [26, 160, 80], [24, 160, 80], [22, 80, 40], [22, 80, 40], [22, 40, 0]];
const majorFonts = '<w:rFonts w:asciiTheme="majorHAnsi" w:eastAsiaTheme="majorEastAsia" w:hAnsiTheme="majorHAnsi" w:cstheme="majorBidi"/>';

/** Word's own styles, added to a document that does not have them. `normal` is the id of its default paragraph style. */
function builtInStyle(name: string, id: string, normal: string | undefined, theme: boolean): XEl {
  const toc = /^toc (\d)$/.exec(name);
  const base = normal ? `<w:basedOn w:val="${escAttr(normal)}"/>` : '';
  const next = normal ? `<w:next w:val="${escAttr(normal)}"/>` : '';
  const major = theme ? majorFonts : '';
  const style = (type: string, inner: string): XEl => fromXml(`<w:style w:type="${type}" w:styleId="${id}"><w:name w:val="${name}"/>${inner}</w:style>`);
  const h = /^heading (\d)$/.exec(name);
  if (h) {
    const [size, before, after] = HEADING_LOOK[Number(h[1]) - 1];
    return style(
      'paragraph',
      `${base}${next}<w:uiPriority w:val="9"/><w:qFormat/><w:pPr><w:keepNext/><w:keepLines/><w:spacing w:before="${before}" w:after="${after}"/><w:outlineLvl w:val="${Number(h[1]) - 1}"/></w:pPr>` +
        `<w:rPr>${major}${h[1] === '4' || h[1] === '6' ? '<w:i/><w:iCs/>' : ''}<w:color w:val="0F4761"/><w:sz w:val="${size}"/><w:szCs w:val="${size}"/></w:rPr>`,
    );
  }
  if (toc) return style('paragraph', `${base}${next}<w:autoRedefine/><w:uiPriority w:val="39"/><w:unhideWhenUsed/><w:pPr><w:spacing w:after="100"/><w:ind w:left="${(Number(toc[1]) - 1) * 220}"/></w:pPr>`);
  switch (name) {
    case 'TOC Heading': // (`normal` is the style Heading 1 here)
      return style('paragraph', `${base}<w:uiPriority w:val="39"/><w:unhideWhenUsed/><w:qFormat/><w:pPr><w:numPr><w:numId w:val="0"/></w:numPr><w:outlineLvl w:val="9"/></w:pPr>`);
    case 'Title':
      return style('paragraph', `${base}${next}<w:uiPriority w:val="10"/><w:qFormat/><w:pPr><w:spacing w:after="80" w:line="240" w:lineRule="auto"/><w:contextualSpacing/></w:pPr><w:rPr>${major}<w:spacing w:val="-10"/><w:kern w:val="28"/><w:sz w:val="56"/><w:szCs w:val="56"/></w:rPr>`);
    case 'Subtitle':
      return style('paragraph', `${base}${next}<w:uiPriority w:val="11"/><w:qFormat/><w:rPr>${major}<w:color w:val="595959"/><w:spacing w:val="15"/><w:sz w:val="28"/><w:szCs w:val="28"/></w:rPr>`);
    case 'Quote':
      return style('paragraph', `${base}${next}<w:uiPriority w:val="29"/><w:qFormat/><w:pPr><w:spacing w:before="160"/><w:jc w:val="center"/></w:pPr><w:rPr><w:i/><w:iCs/><w:color w:val="404040"/></w:rPr>`);
    case 'footnote text':
    case 'endnote text':
      return style('paragraph', `${base}<w:uiPriority w:val="99"/><w:semiHidden/><w:unhideWhenUsed/><w:pPr><w:spacing w:after="0" w:line="240" w:lineRule="auto"/></w:pPr><w:rPr><w:sz w:val="20"/><w:szCs w:val="20"/></w:rPr>`);
    case 'footnote reference':
    case 'endnote reference':
      return style('character', '<w:uiPriority w:val="99"/><w:semiHidden/><w:unhideWhenUsed/><w:rPr><w:vertAlign w:val="superscript"/></w:rPr>');
    case 'List Paragraph':
      return style('paragraph', `${base}<w:uiPriority w:val="34"/><w:qFormat/><w:pPr><w:ind w:left="720"/><w:contextualSpacing/></w:pPr>`);
    case 'Hyperlink':
      return style('character', '<w:uiPriority w:val="99"/><w:unhideWhenUsed/><w:rPr><w:color w:val="0563C1"/><w:u w:val="single"/></w:rPr>');
    default: {
      const line = (side: string): string => `<w:${side} w:val="single" w:sz="4" w:space="0" w:color="auto"/>`;
      return style('table', `<w:uiPriority w:val="39"/><w:pPr><w:spacing w:after="0" w:line="240" w:lineRule="auto"/></w:pPr><w:tblPr><w:tblInd w:w="0" w:type="dxa"/><w:tblBorders>${['top', 'left', 'bottom', 'right', 'insideH', 'insideV'].map(line).join('')}</w:tblBorders><w:tblCellMar><w:top w:w="0" w:type="dxa"/><w:left w:w="108" w:type="dxa"/><w:bottom w:w="0" w:type="dxa"/><w:right w:w="108" w:type="dxa"/></w:tblCellMar></w:tblPr>`);
    }
  }
}

const STYLE_KEYS: Record<string, string> = {
  title: 'Title', subtitle: 'Subtitle', quote: 'Quote',
  heading1: 'heading 1', heading2: 'heading 2', heading3: 'heading 3', heading4: 'heading 4', heading5: 'heading 5', heading6: 'heading 6',
};
const keyOfStyle = (name: string): string | undefined => Object.keys(STYLE_KEYS).find((k) => STYLE_KEYS[k].toLowerCase() === name.toLowerCase());

/** Paragraph tag and class for a style name (as STYLE_MAP does for the Preview; one element per paragraph). */
function blockTag(name: string): [string, string] {
  const n = name.toLowerCase();
  const h = /^heading ([1-6])$/.exec(n);
  if (h) return [`h${h[1]}`, ''];
  if (n === 'title') return ['h1', 'doc-title'];
  if (n === 'subtitle') return ['p', 'doc-subtitle'];
  if (n === 'toc heading') return ['h2', 'doc-toc-heading'];
  if (n === 'quote' || n === 'block text') return ['p', 'doc-quote'];
  if (n === 'intense quote') return ['p', 'doc-quote doc-quote-intense'];
  if (n === 'caption') return ['p', 'doc-caption'];
  if (/^(code|code block|source code|html preformatted|plain text|macro text)$/.test(n)) return ['p', 'doc-code'];
  return ['p', ''];
}

// ----- pictures -----

/** Type and size in pixels of a picture Word can show, from its first bytes. (Word does not look at the EXIF turn of a photo: the page draws such a photo upright first.) */
export function docxPicture(data: Uint8Array): { type: 'image/png' | 'image/jpeg' | 'image/gif' | 'image/bmp'; ext: string; width: number; height: number } | undefined {
  const b = Buffer.from(data.buffer, data.byteOffset, data.byteLength);
  const ok = <T extends { width: number; height: number }>(r: T): T | undefined => (r.width > 0 && r.height > 0 ? r : undefined);
  if (b.length > 33 && b.readUInt32BE(0) === 0x89504e47) return ok({ type: 'image/png', ext: 'png', width: b.readUInt32BE(16), height: b.readUInt32BE(20) });
  if (b.length > 13 && /^GIF8[79]a$/.test(b.toString('latin1', 0, 6))) return ok({ type: 'image/gif', ext: 'gif', width: b.readUInt16LE(6), height: b.readUInt16LE(8) });
  if (b.length > 54 && b.toString('latin1', 0, 2) === 'BM') return ok({ type: 'image/bmp', ext: 'bmp', width: Math.abs(b.readInt32LE(18)), height: Math.abs(b.readInt32LE(22)) });
  if (b.length > 4 && b.readUInt16BE(0) === 0xffd8) {
    for (let at = 2; at + 9 < b.length && b[at] === 0xff; ) {
      const m = b[at + 1];
      if (m === 0xff) {
        at++;
        continue;
      }
      if (m >= 0xc0 && m <= 0xcf && m !== 0xc4 && m !== 0xc8 && m !== 0xcc) {
        return ok({ type: 'image/jpeg', ext: 'jpeg', width: b.readUInt16BE(at + 7), height: b.readUInt16BE(at + 5) });
      }
      at += 2 + b.readUInt16BE(at + 2);
    }
  }
  return undefined;
}

// ----- the open document -----

interface XmlPart {
  /** The text in the file; undefined = a part added by an edit. */
  base?: string;
  /** Holder: its children are the XML declaration and the root element. */
  doc: XEl;
}

type Patch = { part: string; el: XEl; at: number; del: XNode[]; ins: XNode[] } | { added: string; xml?: XmlPart; bin?: Uint8Array };

/** A part with paragraphs: the body, a header or a footer. */
interface Story {
  part: string;
  path: string;
  kind: 'body' | 'header' | 'footer';
  pages?: 'default' | 'first' | 'even';
}

/** A paragraph, table, row or cell in the current state. Rebuilt after every edit. */
interface Ref {
  el: XEl;
  kind: 'p' | 'tbl' | 'tr' | 'tc' | 'other';
  /** The element whose children contain it. */
  box: XEl;
  story: Story;
  up?: Ref;
  sub: Ref[];
  /** Why it cannot be edited. */
  lock?: string;
  /** Position in document order (paragraphs). */
  at: number;
  label?: string;
  num?: ListNum;
  /** Names of bookmarks that start between the blocks before this paragraph. */
  marks?: string[];
  /** A cell: the text format that the table style gives it. */
  run?: RunLook;
}

interface ParaInfo {
  segs: Seg[];
  len: number;
  pPr?: XEl;
  styleId?: string;
  /** Styles + direct formatting. */
  look: ParaLook;
  numId?: string;
  lvl: number;
  /** Fields that go over the edge of the paragraph. */
  field: [number, number];
  notes: string[];
  comments: string[];
  bookmarks: { name: string; o: number }[];
  revisions: number;
  sect: boolean;
  /** Its paragraph mark or its format is a tracked change. */
  tracked: boolean;
}

interface Undo {
  patches: Patch[];
  before?: DocxPos;
  after?: DocxPos;
}

/** Relationship ids in a picture. */
const PIC_REL_RE = /\sr:\w+="([^"]+)"/g;
const DOC_REL = `${R_NS}/officeDocument`;
const TRACK_RE = /^w:(ins|del|moveFrom|moveTo|cellIns|cellDel|cellMerge|\w+Change)$/;
const EMU_PER_PT = 12700;
const MAX_NEW_PARAS = 20_000;
const LOCKED_BLOCK = 'This part of the document (a content control, a table of contents or another special block) is kept as it is and cannot be edited here.';

const relsPathOf = (path: string): string => path.replace(/([^/]*)$/, '_rels/$1.rels');
function resolveTarget(from: string, target: string): string {
  const out = target.startsWith('/') ? [] : from.split('/').slice(0, -1);
  for (const piece of target.split('/')) {
    if (piece === '..') out.pop();
    else if (piece && piece !== '.') out.push(piece);
  }
  return out.join('/');
}

function rootOf(part: XmlPart): XEl {
  return part.doc.k.find(isEl)!;
}

const cssFont = (font: string): string => `'${font.replace(/['"\\;<>&{}]/g, '')}'`;
const esc = (text: string): string => text.replace(/[&<>"]/g, (c) => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;' })[c]!);

class DocxEngine implements EditEngine<DocxOp, DocxChange> {
  readonly ops = ['text', 'format', 'para', 'list', 'replaceAll', 'tableInsert', 'tableEdit', 'cellMerge', 'cellSplit', 'cellShade', 'cellBorders', 'pictureInsert', 'pictureSet', 'pictureDelete', 'picturePaste', 'link', 'bookmarkAdd', 'bookmarkDelete', 'pageSetup', 'pageBreak', 'line', 'headerAdd', 'revision', 'formatPaste', 'case', 'commentAdd', 'commentSet', 'commentDelete', 'commentReply', 'commentDone', 'noteAdd', 'noteSet', 'noteDelete', 'fieldInsert', 'fieldDelete', 'contents', 'paste', 'track'];
  private readonly xml = new Map<string, XmlPart>();
  private readonly bin = new Map<string, Uint8Array>();
  private readonly texts = new Map<string, string>();
  private readonly touched = new Set<string>();
  private stories: Story[] = [];
  private styles!: DocStyles;
  private lists!: Map<string, ListNum>;
  private fonts: { major?: string; minor?: string } = {};
  private main = '';
  private infos = new WeakMap<XEl, ParaInfo>();
  private htmls = new WeakMap<XEl, { key: string; html: string }>();
  private refs = new Map<number, Ref>();
  private paras: Ref[] = [];
  private tops: Ref[][] = [];
  private noteNo = new Map<string, string>();
  private noteText = new Map<string, string>();
  /** Notes with more than text in them. */
  private readonly noteFixed = new Set<string>();
  private commentText: Omit<DocxComment, 'p'>[] = [];
  /** Comments on the text of a footnote or endnote, a part that is only read here. */
  private readonly noteComments = new Set<string>();
  /** Why the comments cannot be changed. */
  private commentLock = '';
  private nextId = 1;
  private patches: Patch[] = [];
  /** What the webviews show: own html of every paragraph, frame of every table, and the top-level ids per story. */
  private shown: { own: Map<number, string>; tops: number[][]; extras: string; stories: string } = { own: new Map(), tops: [], extras: '', stories: '' };
  private hints: string[] = [];
  private partNames = '';
  private chars = 0;
  private elements = 0;
  /** The picture that was copied or cut last, with the relationships it uses. */
  private clip?: { no: number; node: XEl; path: string; rels: Map<string, { type: string; target: string; external: boolean }> };
  /** The format that was copied last. `pPr` counts only with `para`. */
  private brush?: { no: number; look: RunLook; pr: XEl[]; para: boolean; pPr: XEl[]; uses: string[] };
  /** Track changes is on. */
  private track = false;
  /** The name in new tracked changes. */
  private author = 'Author';
  /** The highest id of a tracked change, a comment or a bookmark; 0 = not looked up yet. */
  private lastRev = 0;
  /** The highest number of an id, per part of relations. */
  private readonly lastRel = new Map<string, number>();
  /** The relations by id, per part of relations: a document can have thousands of links. */
  private readonly relIds = new Map<string, Map<string, XEl>>();

  private constructor(
    private readonly base: Uint8Array,
    private readonly zip: ZipPackage,
    private readonly limited: boolean,
  ) {}

  // ----- open -----

  /** `limited` = false: a file this engine just wrote (an edit may take it over the limits, it must still be saved). */
  static async open(base: Uint8Array, limited = true): Promise<DocxEngine> {
    if (base.length === 0) throw blocked('This file is empty (0 bytes). Open it in Word once and save it, then it can be edited here.');
    if (startsWith(base, OLE_SIGNATURE)) throw blocked('This file is password-protected or an old .doc file, so it cannot be edited here.');
    let zip: ZipPackage;
    try {
      zip = parseZip(base);
    } catch (err) {
      if (err instanceof ZipError) throw blocked(`This file cannot be edited here: ${err.message}.`);
      throw err;
    }
    const names = zip.entries.map((e) => e.name);
    if (names.some((n) => /^\/?_xmlsignatures\//i.test(n))) throw blocked('This document is digitally signed. An edit would break the signature, so it is view-only.');
    if (names.some((n) => /(^|\/)vbaProject\.bin$/i.test(n))) throw blocked('This document contains macros, so it is view-only.');
    const engine = new DocxEngine(base, zip, limited);
    try {
      await engine.load();
    } catch (err) {
      if (err instanceof EngineRefusal) throw err;
      throw blocked(`This document cannot be edited here: ${err instanceof Error ? err.message : String(err)}.`);
    }
    return engine;
  }

  /** The parts are read into objects: the limits are for all of them together. */
  private async readText(path: string, entry: ZipEntry): Promise<string> {
    this.chars += entry.usize;
    if (this.limited && this.chars > MAX_XML_CHARS) throw blocked('This document is too large to be edited here.');
    const data = await readEntry(this.zip, entry);
    let text: string;
    try {
      text = new TextDecoder('utf-8', { fatal: true, ignoreBOM: true }).decode(data);
    } catch {
      throw new Error(`its part ${path} is not UTF-8 text`);
    }
    // New letters are written as UTF-8: with another name in the declaration Word would read them wrong.
    const declared = /^\ufeff?<\?xml\s[^>]*?\bencoding\s*=\s*["']([^"']*)["']/.exec(text)?.[1];
    if (declared !== undefined && !/^utf-?8$/i.test(declared)) throw new Error(`its part ${path} is not UTF-8 text`);
    try {
      checkXml(text, path, () => {
        if (++this.elements > MAX_XML_ELEMENTS && this.limited) throw blocked('This document is too large to be edited here.');
      });
    } catch (err) {
      if (err instanceof EngineRefusal) throw err;
      throw new Error(`its part ${path} is damaged (${err instanceof Error ? err.message : String(err)})`);
    }
    return text;
  }

  /** Reads an XML part and checks that writing it back gives the same text. */
  private async loadXml(path: string): Promise<XmlPart | undefined> {
    const entry = this.zip.get(path);
    if (!entry) return undefined;
    const known = this.xml.get(path);
    if (known) return known;
    const text = await this.readText(path, entry);
    const part: XmlPart = { base: text, doc: parseX(text) };
    if (xmlOf(part.doc) !== text) throw new Error(`its part ${path} has an unusual form`);
    this.xml.set(path, part);
    return part;
  }

  private async load(): Promise<void> {
    const types = await this.loadXml('[Content_Types].xml');
    const top = await this.loadXml('_rels/.rels');
    if (!types || !top || rootOf(types).n !== 'Types' || rootOf(top).n !== 'Relationships') throw new Error('its package lists have an unusual form');
    if (/macroEnabled/i.test(types.base!)) throw blocked('This document contains macros, so it is view-only.');
    const rel = kids(rootOf(top)).find((r) => attr(r, 'Type') === DOC_REL);
    if (!rel) {
      if (/purl\.oclc\.org/.test(top.base!)) throw blocked('This document uses the "Strict Open XML" format, which FileStudio can only show. Save it in Word as a normal .docx to edit it here.');
      throw new Error('it has no Word document part');
    }
    this.main = resolveTarget('', attr(rel, 'Target') ?? '');
    const main = await this.loadXml(this.main);
    if (!main) throw new Error('it has no Word document part');
    const checkRoot = (path: string, name: string): XEl => {
      const root = rootOf(this.xml.get(path)!);
      const r = attr(root, 'xmlns:r');
      if (root.n !== name || attr(root, 'xmlns:w') !== W_NS || (r !== undefined && r !== R_NS)) throw new Error('its XML uses unusual names');
      if (findEl(root, (e) => e.o.includes('xmlns:w=') || (e.o.includes('xmlns:r=') && attr(e, 'xmlns:r') !== R_NS))) throw new Error('its XML uses unusual names');
      return root;
    };
    const root = checkRoot(this.main, 'w:document');
    const body = kid(root, 'w:body');
    if (!body?.c) throw new Error('it has no text body');

    const relsPart = await this.loadXml(relsPathOf(this.main));
    if (relsPart && rootOf(relsPart).n !== 'Relationships') throw new Error('its package lists have an unusual form');
    const target = (type: string): string | undefined => {
      const r = this.rels(this.main).find((x) => attr(x, 'Type') === `${R_NS}/${type}`);
      return r && resolveTarget(this.main, attr(r, 'Target') ?? '');
    };
    const load = async (type: string): Promise<XEl | undefined> => {
      const path = target(type);
      const part = path ? await this.loadXml(path) : undefined;
      return part && rootOf(part);
    };
    const settings = await load('settings');
    const lock = kid(settings, 'w:documentProtection');
    if ((lock && onOff(withAttrs(lock, { 'w:val': attr(lock, 'w:enforcement') ?? '0' }))) || attr(kid(settings, 'w:writeProtection'), 'w:hash') || attr(kid(settings, 'w:writeProtection'), 'w:hashValue')) {
      throw blocked('This document is protected against changes, so it is view-only. The protection can be removed in Word.');
    }
    try {
      this.author = userInfo().username.replace(XML_BAD_CHARS_RE, '').trim() || 'Author';
    } catch {
      // (no user name on this system)
    }
    this.track = this.isTracked();
    if (this.track) this.hints.push('Track changes is on in this document: your edits are marked as changes. The switch is in the menu Changes.');
    const styles = await load('styles');
    if (styles && attr(styles, 'xmlns:w') !== W_NS) throw new Error('its XML uses unusual names');
    const numbering = await load('numbering');
    if (numbering && attr(numbering, 'xmlns:w') !== W_NS) throw new Error('its XML uses unusual names');
    const themePath = target('theme');
    const theme = themePath && this.zip.get(themePath);
    if (theme && theme.usize < 4 << 20) {
      const text = (await readEntry(this.zip, theme)).toString('utf8');
      const font = (which: string): string | undefined => new RegExp(`<a:${which}Font>\\s*<a:latin\\s[^>]*typeface="([^"]+)"`).exec(text)?.[1];
      this.fonts = { major: font('major'), minor: font('minor') };
    }

    for (const { path, kind } of this.headerRefs()) {
      if (!(await this.loadXml(path))) continue;
      checkRoot(path, kind === 'header' ? 'w:hdr' : 'w:ftr');
      await this.loadXml(relsPathOf(path));
    }
    this.readStories();
    for (const [type, item] of [['footnotes', 'w:footnote'], ['endnotes', 'w:endnote']]) {
      const path = target(type);
      const entry = path ? this.zip.get(path) : undefined;
      if (!entry) continue;
      const text = await this.readText(path!, entry);
      for (const [, id] of text.matchAll(/<w:commentReference\s[^>]*?w:id="([^"]*)"/g)) this.noteComments.add(id);
      const part: XmlPart = { base: text, doc: parseX(text) };
      const root = part.doc.k.find(isEl);
      for (const n of kids(root, item)) this.noteText.set(`${type.slice(0, -1)}:${attr(n, 'w:id')}`, plainText(n).trim());
      // (else the notes are shown, but cannot be changed)
      if (xmlOf(part.doc) === text && root?.n === `w:${type}` && attr(root, 'xmlns:w') === W_NS) this.xml.set(path!, part);
    }
    this.readNotes();
    const comments = await load('comments');
    if (comments && (comments.n !== 'w:comments' || attr(comments, 'xmlns:w') !== W_NS)) this.commentLock = 'The comments of this document use unusual names, so they cannot be changed here.';
    try {
      for (const name of COMMENT_PARTS) {
        const path = this.commentPart(name);
        if (path) await this.loadXml(path);
      }
    } catch {
      this.commentLock = 'A part of the comments in this document cannot be read, so they cannot be changed here.';
    }
    this.readComments();
    this.partNames = this.zip.entries.map((e) => e.name).join('\n').toLowerCase();
    this.readShared();
    this.reindex();
    this.shown = this.render();
  }

  // ----- parts -----

  private rels(path: string): XEl[] {
    const part = this.xml.get(relsPathOf(path));
    return part ? kids(rootOf(part), 'Relationship') : [];
  }

  private relMap(path: string): Map<string, XEl> {
    const relsPath = relsPathOf(path);
    let ids = this.relIds.get(relsPath);
    if (!ids) this.relIds.set(relsPath, (ids = new Map(this.rels(path).map((r) => [attr(r, 'Id') ?? '', r]))));
    return ids;
  }

  private relTarget(path: string, id: string | undefined): { target: string; external: boolean } | undefined {
    const rel = id === undefined ? undefined : this.relMap(path).get(id);
    if (!rel) return undefined;
    const target = attr(rel, 'Target') ?? '';
    const external = attr(rel, 'TargetMode') === 'External';
    return { external, target: external ? target : resolveTarget(path, target) };
  }

  private box(story: Story): XEl {
    const root = rootOf(this.xml.get(story.path)!);
    return story.kind === 'body' ? kid(root, 'w:body')! : root;
  }

  private rootFor(name: 'styles' | 'numbering' | 'settings'): { path?: string; root?: XEl } {
    const rel = this.rels(this.main).find((x) => attr(x, 'Type') === `${R_NS}/${name}`);
    const path = rel && resolveTarget(this.main, attr(rel, 'Target') ?? '');
    const part = path === undefined ? undefined : this.xml.get(path);
    return { path, root: part && rootOf(part) };
  }

  /** The part with the comments, or one of the parts that Word keeps beside it (answers, ids). */
  private commentPart(name: string): string | undefined {
    const rel = this.rels(this.main).find((x) => attr(x, 'TargetMode') !== 'External' && attr(x, 'Type')?.endsWith(`/relationships/${name}`));
    return rel && resolveTarget(this.main, attr(rel, 'Target') ?? '');
  }

  private commentRoot(name: string): XEl | undefined {
    const part = this.xml.get(this.commentPart(name) ?? '');
    return part && rootOf(part);
  }

  private readComments(): void {
    const list = kids(this.commentRoot('comments'), 'w:comment');
    const byPara = new Map(list.map((c) => [paraIdOf(c), attr(c, 'w:id') ?? '']));
    const more = kids(this.commentRoot('commentsExtended'));
    const up = new Map(more.map((e) => [localAttr(e, 'paraId'), localAttr(e, 'paraIdParent')]));
    /** The comment that starts the thread: other programs also answer an answer. */
    const parentOf = (paraId: string | undefined): string | undefined => {
      let top = up.get(paraId);
      const seen = new Set([paraId]);
      for (let next = up.get(top); next && byPara.has(next); next = up.get(top)) {
        if (seen.has(top)) return undefined; // (they answer each other)
        seen.add(top);
        top = next;
      }
      return top && byPara.get(top);
    };
    const done = new Set(more.filter((e) => /^(1|true|on)$/.test(localAttr(e, 'done') ?? '')).map((e) => localAttr(e, 'paraId')));
    this.commentText = list.map((c) => {
      const lines = paraLines(c);
      const replyTo = parentOf(paraIdOf(c));
      return { id: attr(c, 'w:id') ?? '', author: attr(c, 'w:author') ?? '', date: attr(c, 'w:date') ?? '', text: lines ? lines.join('\n') : plainText(c).trim(), ...(replyTo ? { replyTo } : {}), ...(paraIdOf(c) && done.has(paraIdOf(c)) ? { done: true as const } : {}), ...(lines ? {} : { fixed: true as const }) };
    });
  }

  private notePart(kind: NoteKind): string | undefined {
    const rel = this.rels(this.main).find((x) => attr(x, 'Type') === `${R_NS}/${kind}s`);
    return rel && resolveTarget(this.main, attr(rel, 'Target') ?? '');
  }

  private noteRoot(kind: NoteKind): XEl | undefined {
    const part = this.xml.get(this.notePart(kind) ?? '');
    return part && rootOf(part);
  }

  private readNotes(): void {
    for (const kind of ['footnote', 'endnote'] as const) {
      const root = this.noteRoot(kind);
      if (!root) continue;
      for (const n of kids(root, `w:${kind}`)) {
        const key = `${kind}:${attr(n, 'w:id')}`;
        const lines = paraLines(n);
        this.noteText.set(key, lines ? lines.join('\n').trim() : plainText(n).trim());
        if (lines) this.noteFixed.delete(key);
        else this.noteFixed.add(key);
      }
    }
  }

  /** The section properties in document order (the last one belongs to the end of the body). */
  private sections(): XEl[] {
    const body = this.box({ part: 'body', path: this.main, kind: 'body' });
    const out: XEl[] = [];
    const walk = (el: XEl): void => {
      for (const k of kids(el)) {
        if (k.n === 'w:sectPr') out.push(k);
        else if (k.n === 'w:p') {
          const s = kid(kid(k, 'w:pPr'), 'w:sectPr');
          if (s) out.push(s);
        } else if (k.n === 'w:sdt' || k.n === 'w:sdtContent' || k.n === 'w:customXml') walk(k);
      }
    };
    walk(body);
    return out;
  }

  /** Text width of the last section in points. */
  private textWidth(): number {
    const sect = this.sections().pop();
    const size = int(attr(kid(sect, 'w:pgSz'), 'w:w')) ?? 12240;
    const mar = kid(sect, 'w:pgMar');
    const width = size - (int(attr(mar, 'w:left')) ?? 1440) - (int(attr(mar, 'w:right')) ?? 1440);
    return width > 400 ? width / 20 : 468;
  }

  /** Styles and list definitions (again after an edit that added one). */
  private readShared(): void {
    this.styles = new DocStyles(this.rootFor('styles').root, this.fonts);
    this.lists = readNumbering(this.rootFor('numbering').root, this.styles);
    this.infos = new WeakMap();
    this.htmls = new WeakMap();
  }

  // ----- changing the tree -----

  private splice(part: string, el: XEl, at: number, count: number, ...ins: XNode[]): void {
    if (!el.c && el.n) throw new Error('splice into an empty element');
    const del = el.k.splice(at, count, ...ins);
    this.patches.push({ part, el, at, del, ins });
    this.touched.add(part);
    this.texts.delete(part);
    this.relIds.delete(part);
  }

  private patchBack(p: Patch, forward: boolean): void {
    if ('added' in p) {
      for (const map of [this.xml, this.bin, this.relIds] as Map<string, unknown>[]) map.delete(p.added);
      if (forward && p.xml) this.xml.set(p.added, p.xml);
      if (forward && p.bin) this.bin.set(p.added, p.bin);
      return;
    }
    const [out, back] = forward ? [p.del, p.ins] : [p.ins, p.del];
    if (out.some((node, i) => p.el.k[p.at + i] !== node)) throw new Error('the undo data does not fit the document');
    p.el.k.splice(p.at, out.length, ...back);
    this.touched.add(p.part);
    this.texts.delete(p.part);
    this.relIds.delete(p.part);
  }

  private addPart(name: string, content: { xml: string } | { bin: Uint8Array }): void {
    if (this.hasPart(name)) throw new Error(`the part ${name} exists`);
    const patch: Patch = 'xml' in content ? { added: name, xml: { doc: parseX(content.xml) } } : { added: name, bin: content.bin };
    this.patches.push(patch);
    this.patchBack(patch, true);
  }

  private hasPart(name: string): boolean {
    return Boolean(this.zip.get(name)) || this.xml.has(name) || this.bin.has(name);
  }

  /** Adds a child to the root element of a part, before the first child with one of these names. */
  private addToRoot(path: string, child: XEl, before: string[] = []): void {
    const part = this.xml.get(path)!;
    const root = rootOf(part);
    if (!root.c) {
      this.splice(path, part.doc, part.doc.k.indexOf(root), 1, withKids(root, [child]));
      return;
    }
    const at = root.k.findIndex((k) => isEl(k) && before.includes(k.n));
    let end = root.k.length;
    while (end > 0 && typeof root.k[end - 1] === 'string') end--;
    this.splice(path, root, at < 0 ? end : at, 0, child);
  }

  private addRel(path: string, type: string, target: string, external = false): string {
    const relsPath = relsPathOf(path);
    if (!this.xml.has(relsPath)) {
      if (this.hasPart(relsPath)) throw blocked('The links of this part of the document cannot be read, so nothing can be added here.');
      this.addPart(relsPath, { xml: `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\r\n<Relationships xmlns="${REL_NS}"></Relationships>` });
      this.addType('Default', 'rels', 'application/vnd.openxmlformats-package.relationships+xml');
    }
    let n = this.lastRel.get(relsPath) ?? 0;
    if (!n) for (const r of this.rels(path)) n = Math.max(n, int(/^rId(\d{1,9})$/i.exec(attr(r, 'Id') ?? '')?.[1]) ?? 0);
    this.lastRel.set(relsPath, n + 1);
    const id = `rId${n + 1}`;
    this.addToRoot(relsPath, mk('Relationship', { Id: id, Type: type.includes(':') ? type : `${R_NS}/${type}`, Target: target, ...(external ? { TargetMode: 'External' } : {}) }));
    return id;
  }

  private addType(kind: 'Default' | 'Override', key: string, type: string): void {
    const root = rootOf(this.xml.get('[Content_Types].xml')!);
    const name = kind === 'Default' ? 'Extension' : 'PartName';
    const have = kids(root, kind).find((e) => (attr(e, name) ?? '').toLowerCase() === key.toLowerCase());
    if (!have) this.addToRoot('[Content_Types].xml', mk(kind, { [name]: key, ContentType: type }), kind === 'Default' ? ['Override'] : []);
  }

  /** Path for a target next to the main part ("word/x.xml"), and the relationship target for it. */
  private beside(name: string): string {
    return this.main.replace(/[^/]*$/, name);
  }

  /** ` xmlns:r="…"` when the part does not declare the prefix. */
  private rNs(path: string): Record<string, string> {
    return attr(rootOf(this.xml.get(path)!), 'xmlns:r') ? {} : { 'xmlns:r': R_NS };
  }

  private ensureStyle(name: string, type = 'paragraph'): string {
    const have = this.styles.byName(name, type);
    if (have) return have.id;
    const under = name === 'TOC Heading' ? this.ensureStyle('heading 1') : this.styles.defaultPara?.id;
    let id = name.replace(/(^| )(\w)/g, (_, _space, c: string) => c.toUpperCase());
    while (this.styles.byId.has(id)) id += '1';
    let { path } = this.rootFor('styles');
    if (!path || !this.xml.has(path)) {
      path = this.beside('styles.xml');
      this.addPart(path, { xml: `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\r\n<w:styles xmlns:w="${W_NS}"></w:styles>` });
      this.addRel(this.main, 'styles', 'styles.xml');
      this.addType('Override', `/${path}`, 'application/vnd.openxmlformats-officedocument.wordprocessingml.styles+xml');
    }
    this.addToRoot(path, builtInStyle(name, id, under, Boolean(this.fonts.major)));
    this.readShared();
    return id;
  }

  private ensureList(kind: 'bullet' | 'number'): string {
    let { path } = this.rootFor('numbering');
    if (!path || !this.xml.has(path)) {
      path = this.beside('numbering.xml');
      this.addPart(path, { xml: `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\r\n<w:numbering xmlns:w="${W_NS}"></w:numbering>` });
      this.addRel(this.main, 'numbering', 'numbering.xml');
      this.addType('Override', `/${path}`, 'application/vnd.openxmlformats-officedocument.wordprocessingml.numbering+xml');
    }
    const root = rootOf(this.xml.get(path)!);
    const top = (name: string, key: string): number => Math.max(0, ...kids(root, name).map((e) => int(attr(e, key)) ?? 0));
    const abs = kids(root, 'w:abstractNum').length ? top('w:abstractNum', 'w:abstractNumId') + 1 : 0;
    const num = String(top('w:num', 'w:numId') + 1);
    this.addToRoot(path, newAbstract(abs, kind), ['w:num', 'w:numIdMacAtCleanup']);
    this.addToRoot(path, mk('w:num', { 'w:numId': num }, [mk('w:abstractNumId', { 'w:val': abs })]), ['w:numIdMacAtCleanup']);
    this.readShared();
    return num;
  }

  // ----- index -----

  private info(p: XEl): ParaInfo {
    const cached = this.infos.get(p);
    if (cached) return cached;
    const pPr = kid(p, 'w:pPr');
    const segs = readSegs(p, this.track);
    const styleId = wval(pPr, 'w:pStyle');
    const known = styleId !== undefined && this.styles.byId.get(styleId)?.type === 'paragraph' ? styleId : this.styles.defaultPara?.id;
    const under = this.styles.look(known).para;
    const direct = readParaLook(pPr);
    const look: ParaLook = { ...this.styles.defaults.para, ...under, ...direct };
    let numId = look.numId === '0' ? undefined : look.numId;
    const num = numId === undefined ? undefined : this.lists.get(numId);
    if (!num) numId = undefined;
    let lvl = direct.numId !== undefined || direct.lvl !== undefined ? (look.lvl ?? 0) : (under.lvl ?? 0);
    if (num && direct.numId === undefined && direct.lvl === undefined) {
      const own = num.levels.findIndex((l) => l?.style !== undefined && l.style === known);
      if (own >= 0) lvl = own;
    }
    const notes: string[] = [];
    const comments: string[] = [];
    let revisions = 0;
    const seen = new Set<XEl | Run>();
    const count = (el: XEl | Run): void => {
      if (!seen.has(el)) revisions++;
      seen.add(el);
    };
    const scan = (list: readonly Seg[]): void => {
      for (const s of list) {
        if (this.track) {
          for (const w of s.w) if (w.el.n === 'w:ins') count(w.el);
          if (s.r && kid(s.r.pr, 'w:rPrChange')) count(s.r);
        }
        if (s.inner) scan(s.inner);
        else if (s.obj?.kind === 'note') notes.push(s.obj.info!);
        else if (s.obj?.kind === 'revision') revisions++;
        else if (isEl(s.n?.[0]) && s.n[0].n === 'w:commentReference') comments.push(attr(s.n[0], 'w:id') ?? '');
      }
    };
    scan(segs);
    const bookmarks: ParaInfo['bookmarks'] = [];
    let o = 0;
    for (const s of segs) {
      for (const n of s.inner ? s.inner.flatMap((x) => x.n ?? []) : (s.n ?? [])) if (isEl(n)) for (const name of bookmarksIn(n)) bookmarks.push({ name, o });
      o += segLen(s);
    }
    const mark = kid(pPr, 'w:rPr');
    const tracked = Boolean(kid(pPr, 'w:pPrChange') || kids(mark).some((k) => TRACK_RE.test(k.n)));
    const info: ParaInfo = { segs, len: segsLen(segs), pPr, styleId: known, look, numId, lvl, field: fieldBalance(p), notes, comments, bookmarks, revisions: revisions + (tracked ? 1 : 0), sect: Boolean(kid(pPr, 'w:sectPr')), tracked };
    this.infos.set(p, info);
    return info;
  }

  private idOf(el: XEl): number {
    return (el.id ??= this.nextId++);
  }

  private reindex(): void {
    this.refs = new Map();
    this.paras = [];
    this.tops = [];
    this.noteNo = new Map();
    const count = { footnote: 0, endnote: 0 };
    for (const story of this.stories) {
      const counter = new ListCounter();
      let field = 0;
      const marks: string[] = [];
      const add = (el: XEl, kind: Ref['kind'], box: XEl, up: Ref | undefined, lock: string | undefined): Ref => {
        const ref: Ref = { el, kind, box, story, up, sub: [], lock, at: this.paras.length };
        this.refs.set(this.idOf(el), ref);
        return ref;
      };
      const walk = (box: XEl, up: Ref | undefined, lock: string | undefined, out: Ref[]): void => {
        for (const el of box.k) {
          if (!isEl(el)) continue;
          if (el.n === 'w:p') {
            const info = this.info(el);
            const inField = field > 0 || info.field[0] < 0 || info.field[1] !== 0;
            field = Math.max(0, field + info.field[1]);
            const ref = add(el, 'p', box, up, lock ?? (inField ? LOCKED_BLOCK : undefined));
            this.paras.push(ref);
            out.push(ref);
            if (marks.length) ref.marks = marks.splice(0);
            if (info.numId !== undefined) {
              ref.num = this.lists.get(info.numId)!;
              ref.label = counter.label(info.numId, ref.num, info.lvl);
            }
            for (const key of info.notes) {
              if (this.noteNo.has(key)) continue;
              const kind = key.startsWith('foot') ? 'footnote' : 'endnote';
              this.noteNo.set(key, kind === 'footnote' ? String(++count.footnote) : listNumber(++count.endnote, 'lowerRoman'));
            }
          } else if (el.n === 'w:tbl') {
            const table = add(el, 'tbl', box, up, lock);
            out.push(table);
            this.walkTable(el, table, lock, add, walk, marks);
          } else if (el.n === 'w:sdt' || el.n === 'w:sdtContent' || el.n === 'w:customXml' || TRACK_RE.test(el.n)) walk(el, up, LOCKED_BLOCK, out);
          else if (el.n === 'w:altChunk' || el.n.startsWith('m:')) out.push(add(el, 'other', box, up, LOCKED_BLOCK));
          else if (el.n === 'w:bookmarkStart') marks.push(...bookmarksIn(el));
        }
      };
      const top: Ref[] = [];
      walk(this.box(story), undefined, undefined, top);
      const last = this.paras[this.paras.length - 1];
      if (marks.length && last?.story === story) last.marks = [...(last.marks ?? []), ...marks];
      this.tops.push(top);
    }
  }

  private walkTable(tbl: XEl, table: Ref, lock: string | undefined, add: (el: XEl, kind: Ref['kind'], box: XEl, up: Ref | undefined, lock: string | undefined) => Ref, walk: (box: XEl, up: Ref, lock: string | undefined, out: Ref[]) => void, marks: string[]): void {
    const rows = (box: XEl, inner: string | undefined): void => {
      for (const tr of kids(box)) {
        if (tr.n !== 'w:tr') {
          if (tr.n === 'w:sdt' || tr.n === 'w:sdtContent' || tr.n === 'w:customXml') rows(tr, LOCKED_BLOCK);
          else if (tr.n === 'w:bookmarkStart') marks.push(...bookmarksIn(tr));
          continue;
        }
        const row = add(tr, 'tr', box, table, inner);
        table.sub.push(row);
        const cells = (from: XEl, innerCell: string | undefined): void => {
          for (const tc of kids(from)) {
            if (tc.n === 'w:tc') {
              const cell = add(tc, 'tc', from, row, innerCell);
              row.sub.push(cell);
              walk(tc, cell, innerCell, cell.sub);
            } else if (tc.n === 'w:sdt' || tc.n === 'w:sdtContent' || tc.n === 'w:customXml') cells(tc, LOCKED_BLOCK);
            else if (tc.n === 'w:bookmarkStart') marks.push(...bookmarksIn(tc));
          }
        };
        cells(tr, inner);
      }
    };
    rows(tbl, lock);
  }

  // ----- html -----

  private linkOf(story: Story, wraps: readonly Wrap[]): string | undefined {
    const wrap = [...wraps].reverse().find((w) => w.el.n === 'w:hyperlink');
    if (!wrap) return undefined;
    const target = this.relTarget(story.path, attr(wrap.el, 'r:id'))?.target ?? '';
    const anchor = attr(wrap.el, 'w:anchor');
    return anchor ? `${target}#${anchor}` : target;
  }

  private pictureInfo(story: Story, node: XNode | undefined): { path?: string; width?: number; height?: number; alt: string } {
    if (!isEl(node)) return { alt: '' };
    const blip = findEl(node, (e) => e.n === 'a:blip');
    const old = findEl(node, (e) => e.n === 'v:imagedata');
    const rel = this.relTarget(story.path, attr(blip, 'r:embed') ?? attr(old, 'r:id'));
    const extent = findEl(node, (e) => e.n === 'wp:extent');
    const [cx, cy] = [int(attr(extent, 'cx')), int(attr(extent, 'cy'))];
    const css = attr(findEl(node, (e) => e.n === 'v:shape'), 'style') ?? '';
    const pt = (name: string): number | undefined => {
      const m = new RegExp(`(?:^|;)\\s*${name}\\s*:\\s*([\\d.]+)pt`).exec(css);
      return m ? Number(m[1]) : undefined;
    };
    return {
      path: rel && !rel.external ? rel.target : undefined,
      width: cx ? cx / EMU_PER_PT : pt('width'),
      height: cy ? cy / EMU_PER_PT : pt('height'),
      alt: attr(findEl(node, (e) => e.n === 'wp:docPr'), 'descr') ?? attr(findEl(node, (e) => e.n === 'v:shape'), 'alt') ?? '',
    };
  }

  private objHtml(story: Story, s: Seg): string {
    const o = s.obj!;
    const text = esc(o.text.replace(/\s+/g, ' '));
    const chip = (kind: string, body: string, title = `${LOCK_NAME[o.kind].replace(/^an? /, '').replace(/^./, (c) => c.toUpperCase())}: kept as it is`): string =>
      `<span class="docx-lock" data-len="1" data-lock="${kind}" title="${esc(title)}">${body}</span>`;
    switch (o.kind) {
      case 'image': {
        const pic = this.pictureInfo(story, s.n![0]);
        const size = (name: string, v: number | undefined): string => (v ? ` ${name}="${Math.max(1, Math.round((v * 96) / 72))}"` : '');
        return `<img data-len="1" data-obj="image"${pic.path ? ` data-img="${esc(pic.path)}"` : ''}${o.info === 'old' ? ' data-old="1"' : ''} alt="${esc(pic.alt)}"${size('width', pic.width)}${size('height', pic.height)}>`;
      }
      case 'pageBreak':
      case 'columnBreak':
        return `<span class="docx-break" data-len="1" data-obj="${o.kind}">${o.kind === 'pageBreak' ? 'Page break' : 'Column break'}</span>`;
      case 'line':
        return '<span class="docx-rule" data-len="1" data-obj="line"></span>';
      case 'symbol':
        return `<span data-len="1" data-obj="symbol">${text}</span>`;
      case 'note':
        return `<sup class="docx-lock" data-len="1" data-lock="note" title="${esc(this.noteText.get(o.info!) ?? '')}">[${this.noteNo.get(o.info!) ?? '?'}]</sup>`;
      case 'revision':
        if (o.info === 'ins') return `<ins class="docx-lock" data-len="1" data-lock="revision" title="Inserted text (tracked change)">${text}</ins>`;
        if (o.info === 'del') return `<del class="docx-lock" data-len="1" data-lock="revision" title="${this.track && isEl(s.n?.[0]) ? esc(revTitle('Deleted', s.n[0])) : 'Deleted text (tracked change)'}">${text}</del>`;
        return chip('revision', text, 'Changed format (tracked change)');
      case 'field':
        if (o.info) return `<a class="docx-lock" data-len="1" data-lock="field" href="${esc(o.info)}">${text || '&#8203;'}</a>`;
        return o.simple ? `<span class="docx-lock" data-len="1" data-lock="field" data-simple="1" title="Field: Word keeps it up to date">${text || '&#8203;'}</span>` : chip('field', text || '&#8203;');
      default:
        return chip(o.kind, text || ({ shape: 'Shape', chart: 'Chart', smartArt: 'SmartArt', object: 'Embedded object', equation: 'Equation', control: 'Content control' } as Record<string, string>)[o.kind] || '&#8203;');
    }
  }

  private inlineHtml(ref: Ref, info: ParaInfo, own = false): string {
    const table = this.cellRun(ref);
    const base = this.styles.under(info.styleId, undefined, table);
    let out = '';
    let open = '';
    let text = '';
    let close = '';
    const flush = (): void => {
      if (text) out += open + text + close;
      text = '';
    };
    for (const s of info.segs) {
      if (s.t === undefined && !s.obj) continue;
      const link = this.linkOf(ref.story, s.w);
      let a = '';
      let z = '';
      const wrap = (tag: string, attrs = ''): void => {
        a += `<${tag}${attrs}>`;
        z = `</${tag}>${z}`;
      };
      if (link !== undefined) wrap('a', ` href="${esc(link)}"`);
      if (this.track) {
        const ins = s.w.find((w) => w.el.n === 'w:ins');
        if (ins) wrap('ins', ` class="docx-rev" data-rev="ins" title="${esc(revTitle('Inserted', ins.el))}"`);
        const format = s.obj ? undefined : kid(s.r?.pr, 'w:rPrChange');
        if (format) wrap('span', ` class="docx-rev-format" data-rev="format" title="${esc(revTitle('Format changed', format))}"`);
      }
      if (s.r && (s.t !== undefined || s.obj?.kind === 'symbol')) {
        const look = this.runLook(info, s.r, table);
        const css: string[] = [];
        if (look.b && !base.b) wrap('strong');
        else if (!look.b && base.b) css.push('font-weight:400');
        if (look.i && !base.i) wrap('em');
        else if (!look.i && base.i) css.push('font-style:normal');
        if (look.u && !base.u && link === undefined) wrap('u');
        if (look.strike && !base.strike) wrap('s');
        if (look.vert === 'super' || look.vert === 'sub') wrap(look.vert === 'super' ? 'sup' : 'sub');
        if (look.color && look.color !== base.color && !(link !== undefined && !kid(s.r.pr, 'w:color'))) css.push(`color:#${look.color}`);
        else if (own && base.color && look.color === '' && !table) css.push('color:#000000'); // (automatic again)
        if (look.size && look.size !== base.size) css.push(`font-size:${look.size}pt`);
        const asian = ASIAN_RE.test(s.t ?? '');
        const fonts = [asian && !NOT_ASIAN_RE.test(s.t!) ? '' : look.font !== base.font && look.font, asian && look.asian !== base.asian && look.asian].filter(Boolean) as string[];
        if (fonts.length) css.push(`font-family:${[...new Set(fonts)].map(cssFont).join(',')}`);
        if (Boolean(look.caps) !== Boolean(base.caps)) css.push(`text-transform:${look.caps ? 'uppercase' : 'none'}`);
        if (Boolean(look.smallCaps) !== Boolean(base.smallCaps)) css.push(`font-variant:${look.smallCaps ? 'small-caps' : 'normal'}`);
        const cls = look.vanish && !base.vanish ? ' class="docx-hidden"' : '';
        if (look.hl) wrap('mark', ` data-hl="${look.hl}" style="background-color:${HIGHLIGHTS[look.hl]}"`);
        if (css.length || cls) wrap('span', `${cls}${css.length ? ` style="${css.join(';')}"` : ''}`);
      }
      if (a !== open) {
        flush();
        open = a;
        close = z;
      }
      text += s.t !== undefined ? esc(s.t).replace(/\v/g, '<br>') : this.objHtml(ref.story, s);
    }
    flush();
    return out;
  }

  private runLook(info: ParaInfo, r: Run, table?: RunLook): RunLook {
    return { ...this.styles.under(info.styleId, this.charStyle(r.pr), table), ...readRunLook(r.pr, this.fonts) };
  }

  private charStyle(pr: XEl | undefined): string | undefined {
    const id = wval(pr, 'w:rStyle');
    return id !== undefined && this.styles.byId.get(id)?.type === 'character' ? id : undefined;
  }

  private styleKey(id: string | undefined): string {
    const style = id === undefined ? undefined : this.styles.byId.get(id);
    if (!style || style.isDefault) return 'normal';
    return keyOfStyle(style.name) ?? style.id;
  }

  private paraHtml(ref: Ref): string {
    const info = this.info(ref.el);
    const table = this.cellRun(ref);
    const key = `${table ? JSON.stringify(table) : ''}|${ref.label ?? ''}|${ref.lock ? 1 : 0}|${ref.story.part}|${info.notes.map((n) => `${this.noteNo.get(n)} ${this.noteText.get(n)}`).join()}|${info.segs.some((s) => s.w.length || s.obj?.kind === 'image') ? this.relMap(ref.story.path).size : ''}`;
    const cached = this.htmls.get(ref.el);
    if (cached?.key === key) return cached.html;
    const style = info.styleId === undefined ? undefined : this.styles.byId.get(info.styleId);
    const [tag, cls] = blockTag(style?.name ?? '');
    const look = info.look;
    const css: string[] = [];
    const classes = cls ? [cls] : [];
    const data: string[] = [`data-b="${ref.el.id}"`, `data-n="${info.len}"`, `data-style="${esc(this.styleKey(info.styleId))}"`];
    const align = visualAlign(look);
    if (align !== (look.bidi ? 'right' : 'left')) css.push(`text-align:${align}`);
    if (ref.num) {
      const level = ref.num.levels[info.lvl];
      classes.push('docx-li');
      data.push(`data-list="${level?.fmt === 'bullet' ? 'bullet' : 'number'}"`, `data-level="${info.lvl}"`, `data-label="${esc(ref.label ?? '')}"`);
    } else {
      if (look.left) css.push(`margin-inline-start:${look.left}pt`);
      if (look.first) css.push(`text-indent:${look.first}pt`);
    }
    if (look.right) css.push(`margin-inline-end:${look.right}pt`);
    const direct = readParaLook(info.pPr);
    if (direct.before !== undefined) css.push(`margin-top:${direct.before}pt`);
    if (direct.after !== undefined) css.push(`margin-bottom:${direct.after}pt`);
    if (direct.line !== undefined) css.push(`line-height:${Math.round(direct.line * 1.2 * 100) / 100}`);
    // (the page has its own look for the styles of Word that it knows)
    const own = tag === 'p' && !cls && style !== undefined && !style.isDefault;
    if (tag === 'p' && (table || own)) {
      // The cell has the look of the table style, the page that of normal text: what the style of the paragraph says instead.
      const base = this.styles.under(info.styleId, undefined, table);
      const normal = this.styles.under(undefined, undefined, table);
      const around = table ?? normal;
      if (around.b && !base.b) css.push('font-weight:400');
      if (around.i && !base.i) css.push('font-style:normal');
      if (base.color && base.color !== around.color) css.push(`color:#${base.color}`);
      if (own) {
        if (base.b && !around.b) css.push('font-weight:700');
        if (base.i && !around.i) css.push('font-style:italic');
        if (base.size && base.size !== normal.size) css.push(`font-size:${base.size}pt`);
        if (base.font && base.font !== normal.font) css.push(`font-family:${cssFont(base.font)}`);
        if (base.caps && !around.caps) css.push('text-transform:uppercase');
        if (base.smallCaps && !around.smallCaps) css.push('font-variant:small-caps');
      }
    }
    if (kid(kid(info.pPr, 'w:pBdr'), 'w:bottom') && !info.len) classes.push('docx-hr');
    if (onOff(kid(info.pPr, 'w:pageBreakBefore'))) classes.push('docx-page-before');
    if (info.sect) classes.push('docx-section-end');
    if (ref.lock) data.push('data-locked="1"');
    if (info.comments.length) data.push(`data-comments="${esc(info.comments.join(' '))}"`);
    if (look.bidi) data.push('dir="rtl"');
    const outline = this.outlineOf(ref.el, info.styleId);
    if (outline !== Number(/^heading ([1-6])$/i.exec(style?.name ?? '')?.[1] ?? 0)) data.push(`data-outline="${outline}"`); // (else the tag says it)
    let mark = '';
    if (this.track && info.tracked) {
      const change = kid(info.pPr, 'w:pPrChange');
      if (change) data.push('data-rev-para="1"');
      const own = kids(kid(info.pPr, 'w:rPr')).filter((k) => /^w:(ins|del|moveFrom|moveTo)$/.test(k.n)).pop();
      const gone = own && /^w:(del|moveFrom)$/.test(own.n);
      if (own) mark = `<span class="docx-mark" data-mark="${gone ? 'del' : 'ins'}" title="${esc(revTitle(gone ? 'Deleted end of the paragraph' : 'New paragraph', own))}"></span>`;
    }
    const html = `<${tag} ${data.join(' ')}${classes.length ? ` class="${classes.join(' ')}"` : ''}${css.length ? ` style="${css.join(';')}"` : ''}>${this.inlineHtml(ref, info, own)}${mark}${!info.len || info.segs.filter(segLen).pop()?.t?.endsWith('\v') ? '<br data-fill="1">' : ''}</${tag}>`;
    this.htmls.set(ref.el, { key, html });
    return html;
  }

  /** A table without its paragraphs: \0id\0 stands for each block in a cell. */
  private tableHtml(ref: Ref): string {
    const grid = readGrid(ref.sub.map((r) => r.el), ref.el);
    const lookOf = this.tableLook(ref, grid);
    const outer = this.cellRun(ref);
    const out: string[] = [`<table data-b="${ref.el.id}"${ref.lock ? ' data-locked="1"' : ''}>`];
    const total = grid.widths.reduce((n, w) => n + w, 0);
    if (total > 0 && grid.widths.every((w) => w > 0)) out.push('<colgroup>', ...grid.widths.map((w) => `<col style="width:${Math.round((w / total) * 1000) / 10}%">`), '</colgroup>');
    out.push('<tbody>');
    ref.sub.forEach((row, y) => {
      const head = onOff(kid(kid(row.el, 'w:trPr'), 'w:tblHeader'));
      const rev = this.track ? rowMark(row.el) : undefined;
      out.push(`<tr data-b="${row.el.id}"${rev ? ` data-rev-row="${rev.n === 'w:del' ? 'del' : 'ins'}" title="${esc(revTitle(rev.n === 'w:del' ? 'Deleted row' : 'Inserted row', rev))}"` : ''}>`);
      for (const cell of row.sub) {
        const at = grid.rows[y].find((c) => c.tc === cell.el)!;
        if (at.merge === 'more') continue;
        let rows = 1;
        if (at.merge === 'start') while (grid.rows[y + rows]?.some((c) => c.merge === 'more' && c.from === at.from)) rows++;
        const look = lookOf(y, at, rows);
        cell.run = { ...outer, ...look.run }; // (so that cellRun() has nothing to do)
        const tag = head ? 'th' : 'td';
        out.push(`<${tag} data-b="${cell.el.id}"${cellCss(grid, y, at, rows, look)}${at.span > 1 ? ` colspan="${at.span}"` : ''}${rows > 1 ? ` rowspan="${rows}"` : ''}>`, ...cell.sub.map((b) => `\0${b.el.id}\0`), `</${tag}>`);
      }
      out.push('</tr>');
    });
    out.push('</tbody></table>');
    return out.join('');
  }

  /** What the table and its style say for a cell, without the cell's own format. */
  private tableLook(ref: Ref, grid: ReturnType<typeof readGrid>): (y: number, c: GridCell, rows: number) => CellLook {
    const pr = kid(ref.el, 'w:tblPr');
    const id = wval(pr, 'w:tblStyle');
    const { parts, bands } = this.styles.table(id !== undefined && this.styles.byId.get(id)?.type === 'table' ? id : undefined);
    const own = kid(pr, 'w:tblBorders');
    const look = kid(pr, 'w:tblLook');
    const bits = look ? Number.parseInt(attr(look, 'w:val') ?? '0', 16) || 0 : 0x04a0; // (Word: header row, first column, rows in bands)
    const on = (name: string, bit: number): boolean => {
      const v = attr(look, `w:${name}`);
      return v === undefined ? (bits & bit) !== 0 : /^(1|true|on)$/.test(v);
    };
    const [firstRow, lastRow, firstCol, lastCol] = [on('firstRow', 0x20), on('lastRow', 0x40), on('firstColumn', 0x80), on('lastColumn', 0x100)];
    const [banded, colBanded] = [!on('noHBand', 0x200), !on('noVBand', 0x400)];
    const height = grid.rows.length;
    const width = grid.widths.length;
    const band = (n: number, size: number, from: number, to: number): [number, number, number] => {
      const start = n - ((n - from) % size);
      return [((start - from) / size) % 2, start, Math.min(to, start + size - 1)];
    };
    const [r0, r1, c0, c1] = [firstRow ? 1 : 0, height - (lastRow ? 2 : 1), firstCol ? 1 : 0, width - (lastCol ? 2 : 1)];
    const known = new Map<string, CellLook>();
    return (y, c, rows) => {
      const [top, bottom, left, right] = [y === 0, y + rows === height, c.from === 0, c.from + c.span >= width];
      const [oddRow, rowFrom, rowTo] = band(y, bands[0], r0, r1);
      const [oddCol, colFrom, colTo] = band(c.from, bands[1], c0, c1);
      // (thousands of cells, but few different places)
      const key = [top, bottom, left, right, oddRow, y === rowFrom, y + rows > rowTo, oddCol, c.from === colFrom, c.from + c.span > colTo, y === r0, y + rows > r1, c.from === c0, c.from + c.span > c1].join();
      const same = known.get(key);
      if (same) return same;
      /** Where the parts of the style with this cell start and end: [first row, last row, first column, last column]. */
      const whole: [number, number, number, number] = [0, height - 1, 0, width - 1];
      const at = new Map([['', whole]]);
      const cell: [number, number, number, number] = [y, y + rows - 1, c.from, c.from + c.span - 1];
      const [head, side, foot, edge] = [top && firstRow, left && firstCol, bottom && lastRow && height > 1, right && lastCol && width > 1];
      if (head) at.set('firstRow', [y, cell[1], 0, width - 1]);
      else if (foot) at.set('lastRow', [y, cell[1], 0, width - 1]);
      if (side) at.set('firstCol', [0, height - 1, cell[2], cell[3]]);
      else if (edge) at.set('lastCol', [0, height - 1, cell[2], cell[3]]);
      if (head && side) at.set('nwCell', cell);
      if (head && edge) at.set('neCell', cell);
      if (foot && side) at.set('swCell', cell);
      if (foot && edge) at.set('seCell', cell);
      if (banded && !head && !foot) at.set(oddRow ? 'band2Horz' : 'band1Horz', [rowFrom, rowTo, c0, c1]);
      if (colBanded && !side && !edge) at.set(oddCol ? 'band2Vert' : 'band1Vert', [r0, r1, colFrom, colTo]);
      const met = TABLE_PARTS.flatMap((name) => (at.has(name) && (parts.has(name) || !name) ? [{ part: parts.get(name) ?? { lines: [], run: {} }, area: at.get(name)! }] : []));
      const line = (name: 'top' | 'bottom' | 'left' | 'right'): XEl | null => {
        const inside = name === 'top' || name === 'bottom' ? 'insideH' : 'insideV';
        for (const { part, area } of met) {
          if (area === whole) {
            const direct = borderOf(own, { top, bottom, left, right }[name] ? name : inside);
            if (direct) return direct;
          }
          const edgeOf = { top: cell[0] <= area[0], bottom: cell[1] >= area[1], left: cell[2] <= area[2], right: cell[3] >= area[3] }[name];
          const hit = part.lines.map((el) => borderOf(el, edgeOf ? name : inside)).find(Boolean);
          if (hit) return hit;
        }
        return null;
      };
      const run = Object.assign({}, ...met.map(({ part }) => part.run).reverse()) as RunLook;
      const out: CellLook = { top: line('top'), bottom: line('bottom'), left: line('left'), right: line('right'), fill: met.find(({ part }) => part.fill !== undefined)?.part.fill ?? '', run };
      known.set(key, out);
      return out;
    };
  }

  /** The text format that the table style gives the cell of a paragraph. */
  private cellRun(ref: Ref): RunLook | undefined {
    const cell = ref.up;
    if (cell?.kind !== 'tc') return undefined;
    if (!cell.run) {
      const table = cell.up!.up!;
      const grid = readGrid(table.sub.map((r) => r.el), table.el);
      const look = this.tableLook(table, grid);
      const outer = this.cellRun(table); // (its look goes on in the cells, as on the page)
      table.sub.forEach((row, y) => {
        for (const tc of row.sub) {
          const c = grid.rows[y].find((x) => x.tc === tc.el)!;
          tc.run = { ...outer, ...look(y, c, c.merge === 'more' ? 1 : rowsOf(grid, y, c)).run }; // (not for each hidden cell down the column again)
        }
      });
    }
    return Object.keys(cell.run!).length ? cell.run : undefined;
  }

  private render(): DocxEngine['shown'] {
    const own = new Map<number, string>();
    const add = (ref: Ref): void => {
      const id = ref.el.id!;
      if (ref.kind === 'p') own.set(id, this.paraHtml(ref));
      else if (ref.kind === 'other') own.set(id, `<p data-b="${id}" data-n="0" data-locked="1"><span class="docx-lock" data-lock="other">Content that FileStudio cannot show</span></p>`);
      else {
        own.set(id, this.tableHtml(ref));
        for (const row of ref.sub) for (const cell of row.sub) cell.sub.forEach(add);
      }
    };
    for (const top of this.tops) top.forEach(add);
    return { own, tops: this.tops.map((t) => t.map((r) => r.el.id!)), extras: JSON.stringify(this.extras()), stories: this.stories.map((s) => s.part).join('\n') };
  }

  private full(id: number): string {
    return (this.shown.own.get(id) ?? '').replace(/\0(\d+)\0/g, (_, d: string) => this.full(Number(d)));
  }

  private extras(): DocxExtras {
    const where = new Map<string, number>();
    const marks = new Map<string, number>();
    let revisions = 0;
    for (const ref of this.paras) {
      const info = this.info(ref.el);
      for (const n of info.notes) if (!marks.has(n)) marks.set(n, ref.el.id!);
      revisions += info.revisions;
      for (const c of info.comments) where.set(c, ref.el.id!);
    }
    const notes = [...this.noteNo].map(([id, n]): DocxNote => {
      const kind = id.startsWith('foot') ? 'footnote' : 'endnote';
      return { id, n, kind, text: this.noteText.get(id) ?? '', p: marks.get(id)!, ...(this.noteFixed.has(id) || !this.noteRoot(kind) ? { fixed: true as const } : {}) };
    });
    if (this.track) for (const ref of this.refs.values()) if (ref.kind === 'tr' && rowMark(ref.el)) revisions++;
    const styles = Object.keys(STYLE_KEYS).map((key) => ({ key, name: STYLE_KEYS[key].replace(/^h/, 'H') }));
    const own = [...this.styles.byId.values()].filter((s) => s.type === 'paragraph' && !s.hidden && !s.isDefault && !keyOfStyle(s.name)).map((s) => ({ key: s.id, name: s.name }));
    return {
      styles: [{ key: 'normal', name: 'Normal' }, ...styles, ...own],
      notes,
      comments: this.commentText.map((c) => (where.has(c.id) ? { ...c, p: where.get(c.id) } : c)),
      revisions,
      track: this.track,
      contents: this.contentsOf().length > 0,
      bookmarks: this.paras.flatMap((ref) => [...(ref.marks ?? []), ...this.info(ref.el).bookmarks.map((b) => b.name)].filter((name) => !name.startsWith('_')).map((name) => ({ name, p: ref.el.id! }))),
      canAdd: (['header', 'footer'] as const).filter((k) => !this.sections().some((s) => kids(s, `w:${k}Reference`).some((r) => (attr(r, 'w:type') ?? 'default') === 'default'))),
    };
  }

  private allParts(): DocxPart[] {
    return this.stories.map((s, i) => ({ part: s.part, kind: s.kind, ...(s.pages ? { pages: s.pages } : {}), blocks: this.shown.tops[i].map((id) => ({ id, html: this.full(id) })) }));
  }

  model(): DocxModel {
    return { parts: this.allParts(), hints: this.hints, textWidth: this.textWidth(), author: this.author, ...this.extras() };
  }

  /** Reads the changed tree again and says what the webviews have to replace. */
  private refresh(patches: readonly Patch[], caret: DocxPos | undefined): DocxChange {
    const shared = [this.rootFor('styles').root, this.rootFor('numbering').root];
    if (patches.some((p) => ('added' in p ? /(styles|numbering)\.xml$/.test(p.added) : shared.includes(p.el) || p.el.n === ''))) this.readShared();
    if (patches.some((p) => 'added' in p || (p.part !== this.main && !this.stories.some((s) => s.path === p.part)))) {
      this.readComments();
      this.readNotes();
    }
    this.readTrack();
    this.readStories();
    this.reindex();
    const old = this.shown;
    this.shown = this.render();
    const now = this.shown;
    const change: DocxChange = { parts: [] };
    if (now.stories !== old.stories) change.allParts = this.allParts();
    else {
      this.stories.forEach((story, i) => {
        const [a, b] = [old.tops[i], now.tops[i]];
        let head = 0;
        while (head < a.length && head < b.length && a[head] === b[head]) head++;
        let tail = 0;
        while (tail < a.length - head && tail < b.length - head && a[a.length - 1 - tail] === b[b.length - 1 - tail]) tail++;
        const part: DocxChange['parts'][number] = { part: story.part };
        if (a.length !== head + tail || b.length !== head + tail) {
          part.splice = { at: head, remove: a.length - head - tail, insert: b.slice(head, b.length - tail).map((id) => ({ id, html: this.full(id) })) };
        }
        const set: DocxBlock[] = [];
        const look = (ref: Ref): void => {
          const id = ref.el.id!;
          if (old.own.get(id) !== now.own.get(id)) set.push({ id, html: this.full(id) });
          else if (ref.kind === 'tbl') for (const row of ref.sub) for (const cell of row.sub) cell.sub.forEach(look);
        };
        this.tops[i].forEach((ref, at) => {
          if (at < head || at >= b.length - tail) look(ref);
        });
        if (set.length) part.set = set;
        if (part.splice || part.set) change.parts.push(part);
      });
    }
    if (now.extras !== old.extras) change.extras = this.extras();
    if (caret && this.refs.has(caret.p)) change.caret = caret;
    return change;
  }

  /** The headers and footers the sections use, in document order, each once. */
  private headerRefs(): { path: string; kind: 'header' | 'footer'; pages: NonNullable<Story['pages']> }[] {
    const out: ReturnType<DocxEngine['headerRefs']> = [];
    for (const r of this.sections().flatMap((s) => kids(s))) {
      if (r.n !== 'w:headerReference' && r.n !== 'w:footerReference') continue;
      const target = this.relTarget(this.main, attr(r, 'r:id'));
      if (!target || target.external || out.some((x) => x.path === target.target)) continue;
      const pages = attr(r, 'w:type');
      out.push({ path: target.target, kind: r.n === 'w:headerReference' ? 'header' : 'footer', pages: pages === 'first' || pages === 'even' ? pages : 'default' });
    }
    return out;
  }

  private readStories(): void {
    const parts = this.headerRefs().filter(({ path }) => this.xml.has(path) && rootOf(this.xml.get(path)!).c);
    this.stories = [{ part: 'body', path: this.main, kind: 'body' }, ...parts.map((x): Story => ({ part: x.path, ...x }))];
  }

  // ----- edits: basics -----

  private async run(label: string, before: DocxPos | undefined, edit: () => DocxPos | undefined | void): Promise<EngineStep<DocxChange> | null> {
    this.patches = [];
    try {
      const after = edit() ?? undefined;
      const patches = this.patches;
      if (patches.every((p) => !('added' in p) && xmlOf(...p.del) === xmlOf(...p.ins))) {
        this.rollBack();
        return null;
      }
      const change = this.refresh(patches, after);
      this.patches = [];
      return { label, change, undo: { patches, before, after } satisfies Undo };
    } catch (err) {
      this.rollBack();
      throw err;
    }
  }

  private rollBack(): void {
    const patches = this.patches;
    this.patches = [];
    if (!patches.length) return;
    for (const p of [...patches].reverse()) this.patchBack(p, false);
    this.readComments();
    this.readNotes();
    this.track = this.isTracked();
    this.readShared();
    this.readStories();
    this.reindex();
  }

  undo(step: EngineStep<DocxChange>): DocxChange {
    const { patches, before } = step.undo as Undo;
    for (const p of [...patches].reverse()) this.patchBack(p, false);
    return this.refresh(patches, before);
  }

  redo(step: EngineStep<DocxChange>): DocxChange {
    const { patches, after } = step.undo as Undo;
    for (const p of patches) this.patchBack(p, true);
    return this.refresh(patches, after);
  }

  /** The paragraph of an address, checked. */
  private para(pos: DocxPos): { ref: Ref; info: ParaInfo } {
    const ref = this.refs.get(pos.p);
    if (ref?.kind !== 'p') throw invalid('This paragraph is not in the document any more. Nothing was changed.');
    const info = this.info(ref.el);
    if (pos.o > info.len) throw invalid();
    return { ref, info };
  }

  private editable(pos: DocxPos): { ref: Ref; info: ParaInfo } {
    const hit = this.para(pos);
    if (hit.ref.lock) throw blocked(hit.ref.lock);
    return hit;
  }

  /** Writes a paragraph again with other content / properties. It keeps its id. */
  private setPara(ref: Ref, pPr: XEl | undefined, segs: readonly Seg[]): void {
    if (this.track) pPr = this.trackProps(kid(ref.el, 'w:pPr'), pPr);
    this.replaceBlock(ref, [withKids(ref.el, [...(pPr ? [pPr] : []), ...writeSegs(segs)])]);
  }

  private replaceBlock(ref: Ref, nodes: XNode[]): void {
    this.splice(ref.story.path, ref.box, ref.box.k.indexOf(ref.el), 1, ...nodes);
    if (isEl(nodes[0])) ref.el = nodes[0];
  }

  /** A new paragraph next to `like` (same start tag without its unique ids). */
  private newPara(like: XEl | undefined, pPr: XEl | undefined, segs: readonly Seg[]): XEl {
    const start = like ? withAttrs({ ...like, id: undefined }, { 'w14:paraId': null, 'w14:textId': null }) : mk('w:p');
    const el = withKids(start, [...(pPr ? [pPr] : []), ...writeSegs(segs)]);
    this.idOf(el);
    return el;
  }

  private pProp(pPr: XEl | undefined, name: string, value: XEl | null): XEl | undefined {
    const out = setProp(pPr ?? mk('w:pPr'), P_ORDER, name, value);
    return out.k.length ? out : undefined;
  }

  /** The pieces between two offsets of one paragraph, taken out: [before, inside, after]. */
  private cut(segs: readonly Seg[], from: number, to: number): [Seg[], Seg[], Seg[]] {
    const [left, rest] = splitSegs(segs, from, from === 0 && to === 0 ? 'left' : 'right');
    if (from === to) return [left, [], rest];
    // Marks at the start of the range stay outside of it.
    const lead: Seg[] = [];
    while (rest.length && !segLen(rest[0])) lead.push(rest.shift()!);
    const [mid, right] = splitSegs(rest, to - from, 'right');
    return [[...left, ...lead], mid, right];
  }

  /** Checks that pieces may go; returns the invisible marks that must stay. */
  private drop(segs: readonly Seg[]): Seg[] {
    for (const s of segs) if (s.obj && !s.obj.free && !(this.track && s.obj.info === 'del')) throw blocked(`The selection contains ${LOCK_NAME[s.obj.kind]} that FileStudio keeps as it is. Select the text before or after it.`);
    return segs.filter((s) => !segLen(s) && s.n?.some((n) => isEl(n) && n.n !== 'w:lastRenderedPageBreak' && n.n !== 'w:proofErr'));
  }

  /** Refuses to remove whole blocks that hold protected content or one half of a pair of marks. */
  private assertRemovable(refs: readonly Ref[]): void {
    const pairs = new Map<string, number>();
    const count = (n: XNode): void => {
      const m = isEl(n) && /^(.*)(Start|End)$/.exec(n.n);
      if (m) pairs.set(`${m[1]}:${attr(n as XEl, 'w:id')}`, (pairs.get(`${m[1]}:${attr(n as XEl, 'w:id')}`) ?? 0) + (m[2] === 'Start' ? 1 : -1));
    };
    const look = (ref: Ref): void => {
      if (ref.lock) throw blocked(ref.lock);
      if (ref.kind === 'p') {
        const info = this.info(ref.el);
        if (info.sect) throw blocked('The selection contains a section break. It holds the page settings, so FileStudio keeps it.');
        if (info.tracked && !this.track) throw blocked('The selection contains a tracked change. Accept or reject it first.');
        if (info.comments.length) throw blocked('The selection contains a comment that FileStudio keeps as it is.');
        for (const s of this.drop(info.segs)) s.n?.forEach(count);
      } else if (ref.kind === 'other') throw blocked(LOCKED_BLOCK);
      else ref.el.k.forEach(count); // (Word puts marks between rows, cells and paragraphs too)
      ref.sub.forEach(look);
    };
    refs.forEach(look);
    if ([...pairs.values()].some((n) => n !== 0)) throw blocked('A bookmark or comment starts here and ends in another place, so this part cannot be removed as a whole.');
  }

  /** The run and the link for new text between two lists of pieces. `like`: the first replaced piece. */
  private newText(info: ParaInfo, left: readonly Seg[], right: readonly Seg[], like: Seg | undefined, text: string, format?: DocxFormat, inTable = false): Seg {
    const prev = [...left].reverse().find(segLen);
    const next = right.find(segLen);
    const base = like ?? [...left].reverse().find((s) => s.t !== undefined && s.r) ?? right.find((s) => s.t !== undefined && s.r);
    const both: Wrap[] = [];
    if (prev && next && !prev.inner && !next.inner) for (let i = 0; i < prev.w.length && prev.w[i] === next.w[i]; i++) both.push(prev.w[i]);
    const w = like && like.w.length > both.length ? like.w : both;
    let pr = base?.r ? base.r.pr : this.markFormat(info);
    let r = base?.r;
    if (!r || !sameWraps(base!.w, w)) {
      const link = (pr && this.styles.byId.get(wval(pr, 'w:rStyle') ?? '')?.name) || '';
      if (/^(followed)?hyperlink$/i.test(link) && !w.some((x) => x.el.n === 'w:hyperlink')) {
        const next = setProp(pr!, R_ORDER, 'w:rStyle', null);
        pr = next.k.length ? next : undefined;
      }
      r = { o: '<w:r>', pr, fresh: true };
    }
    if (format) r = { o: '<w:r>', pr: formatRun(r.pr, format, this.styles.under(info.styleId, this.charStyle(r.pr)), text, inTable), fresh: true };
    if (this.track) return this.newTracked({ w, r, t: text }, base, left, right);
    return { w, r, t: text };
  }

  /** The format of the paragraph mark (what Word uses for typing into an empty paragraph). */
  private markFormat(info: ParaInfo): XEl | undefined {
    const mark = kid(info.pPr, 'w:rPr');
    if (!mark) return undefined;
    const k = mark.k.filter((n) => isEl(n) && R_ORDER.includes(n.n));
    return k.length ? withKids({ ...mark }, k) : undefined;
  }

  /** Keeps the look of removed text for the next typing. */
  private withMark(pPr: XEl | undefined, pr: XEl | undefined): XEl | undefined {
    const k = pr?.k.filter((n) => isEl(n) && R_ORDER.includes(n.n) && n.n !== 'w:rStyle') ?? [];
    return k.length && !kid(pPr, 'w:rPr') ? this.pProp(pPr, 'w:rPr', mk('w:rPr', {}, k)) : pPr;
  }

  // ----- edits: text -----

  /** `raw`: a paste, where one line end is not the Enter key. */
  private replaceText(from: DocxPos, to: DocxPos, text: string, format?: DocxFormat, raw = false): DocxPos | undefined {
    if (this.track) return this.replaceTracked(from, to, text, format, raw);
    const a = this.editable(from);
    const b = this.editable(to);
    if (b.ref.at < a.ref.at || (a.ref === b.ref && to.o < from.o)) throw invalid();
    const lines = text.split('\n');
    if (lines.length > MAX_NEW_PARAS) throw blocked(`This text has more than ${MAX_NEW_PARAS.toLocaleString('en-US')} paragraphs. Paste it in smaller pieces.`);
    const same = a.ref.el === b.ref.el;
    if (same && from.o === to.o && text === '\n' && !raw && this.enter(a.ref, a.info, from.o)) return this.enterCaret;
    if ((!same || lines.length > 1) && (a.info.tracked || b.info.tracked)) throw blocked('This paragraph has a tracked change. Accept or reject it first.');

    let left: Seg[];
    let gone: Seg[];
    let right: Seg[];
    let removed = 1;
    const at = a.ref.box.k.indexOf(a.ref.el);
    let marks: Seg[] = [];
    if (same) {
      [left, gone, right] = this.cut(a.info.segs, from.o, to.o);
      marks = this.drop(gone);
    } else {
      if (a.ref.box !== b.ref.box) throw blocked('The selection starts and ends in different table cells or parts of the document. Select text inside one of them.');
      if (a.info.sect) throw blocked('The selection contains a section break. It holds the page settings, so FileStudio keeps it.');
      // tail / lead: the marks at the end of the first and at the start of the last paragraph.
      const [l, g1, tail] = this.cut(a.info.segs, from.o, a.info.len);
      const [lead, g2, r] = this.cut(b.info.segs, 0, to.o);
      [left, gone, right] = [l, [...g1, ...g2], r];
      const end = b.ref.box.k.indexOf(b.ref.el);
      removed = end - at + 1;
      const between: Seg[] = [];
      for (let i = at + 1; i < end; i++) {
        const node = a.ref.box.k[i];
        if (!isEl(node)) continue;
        const ref = node.id === undefined ? undefined : this.refs.get(node.id);
        if (ref?.kind === 'p') {
          const info = this.info(node);
          if (ref.lock) throw blocked(ref.lock);
          if (info.sect) throw blocked('The selection contains a section break. It holds the page settings, so FileStudio keeps it.');
          if (info.tracked) throw blocked('The selection contains a tracked change. Accept or reject it first.');
          between.push(...info.segs);
        } else if (ref?.kind === 'tbl') this.assertRemovable([ref]);
        else if (MARKS.has(node.n)) between.push({ w: NO_WRAP, n: [node] });
        else throw blocked(LOCKED_BLOCK);
      }
      // In the order of the file, so that no mark ends before it starts.
      marks = [g1, tail, between, lead, g2].flatMap((segs) => this.drop(segs));
      gone.push(...between);
    }

    const like = gone.find((s) => s.t !== undefined && s.r);
    const inTable = this.inStyledTable(a.ref);
    const seg = (t: string, l: readonly Seg[], r: readonly Seg[]): Seg[] => (t ? [this.newText(a.info, l, r, like, t, format, inTable)] : []);
    // Properties: the first paragraph wins, except when it is empty and the text of the last one moves up.
    const takeLast = !same && !text && segsLen(left) === 0;
    let pPr = takeLast ? b.info.pPr : a.info.pPr;
    const sect = kid(b.info.pPr, 'w:sectPr') ?? null;
    if (!same && !takeLast && sect) pPr = this.pProp(pPr, 'w:sectPr', sect);
    if (lines.length === 1) {
      const segs = [...left, ...seg(text, left, right), ...marks, ...right];
      if (!segsLen(segs) && like) pPr = this.withMark(pPr, like.r?.pr);
      const el = withKids(a.ref.el, [...(pPr ? [pPr] : []), ...writeSegs(segs)]);
      this.splice(a.ref.story.path, a.ref.box, at, removed, el);
      return { p: from.p, o: from.o + text.length };
    }
    const first = sect ? this.pProp(pPr, 'w:sectPr', null) : pPr;
    const later = this.pProp(pPr, 'w:pageBreakBefore', null);
    const laterNoSect = sect ? this.pProp(later, 'w:sectPr', null) : later;
    const nodes: XNode[] = [withKids(a.ref.el, [...(first ? [first] : []), ...writeSegs([...left, ...seg(lines[0], left, right)])])];
    const run = this.newText(a.info, left, right, like, lines.slice(1).join('') || 'x', format, inTable).r!;
    const line = (t: string): Seg[] => (t ? [{ w: NO_WRAP, r: run, t }] : []);
    for (const t of lines.slice(1, -1)) nodes.push(this.newPara(a.ref.el, t ? laterNoSect : this.withMark(laterNoSect, run.pr), line(t)));
    const lastText = lines[lines.length - 1];
    // Marks that end at the cut stay with the text they belong to.
    const lastSegs = [...line(lastText), ...marks, ...right];
    const last = this.newPara(a.ref.el, segsLen(lastSegs) ? later : this.withMark(later, run.pr), lastSegs);
    nodes.push(last);
    this.splice(a.ref.story.path, a.ref.box, at, removed, ...nodes);
    return { p: last.id!, o: lastText.length };
  }

  // ----- edits: paste with format -----

  private paste(op: Extract<DocxOp, { kind: 'paste' }>): DocxPos | undefined {
    const { ref } = this.editable(op.from);
    const end = this.editable(op.to);
    const joined = op.from.o > 0;
    const goesOn = op.to.o < end.info.len;
    // Every table stands in the place of an empty line; text lines stay before, between and after tables.
    const list: (DocxPasteBlock | undefined)[] = [];
    op.blocks.forEach((b, i) => {
      if ('rows' in b && (i ? 'rows' in op.blocks[i - 1] : joined)) list.push(undefined);
      list.push(b);
    });
    if ('rows' in op.blocks[op.blocks.length - 1]) list.push(undefined);
    const lineOf = (b: DocxPasteBlock | undefined): string => (b && !('rows' in b) ? b.runs.map((r) => r.text).join('') : '');
    const caret = this.replaceText(op.from, op.to, list.map(lineOf).join('\n'), undefined, true)!;
    this.reindex();
    const { box } = ref;
    const els = box.k.slice(0, box.k.findIndex((k) => isEl(k) && k.id === caret.p) + 1).filter((k): k is XEl => isEl(k) && k.n === 'w:p').slice(-list.length);
    const items: { p: number; block: DocxPastePara; at: number; whole: boolean }[] = [];
    list.forEach((b, i) => {
      const el = els[i];
      if (b && 'rows' in b) this.pasteTable(ref, el, b.rows, items);
      else if (b) items.push({ p: this.idOf(el), block: b, at: i ? 0 : op.from.o, whole: (i > 0 || !joined) && (i < list.length - 1 || !goesOn) });
    });
    this.reindex();
    this.pasteFormats(items);
    return caret;
  }

  /** The table takes the place of an empty paragraph; `items` gets its paragraphs. */
  private pasteTable(ref: Ref, line: XEl, rows: readonly { cells: DocxPasteCell[] }[], items: { p: number; block: DocxPastePara; at: number; whole: boolean }[]): void {
    // The grid: which cell covers each place.
    const grid: { cell: DocxPasteCell; x: number; y: number }[][] = rows.map(() => []);
    rows.forEach((row, y) => {
      let x = 0;
      for (const cell of row.cells) {
        while (grid[y][x]) x++;
        if (x + (cell.cols ?? 1) > 63) throw blocked('A Word table can have 63 columns at most.');
        for (let r = y; r < Math.min(rows.length, y + (cell.rows ?? 1)); r++) for (let c = x; c < x + (cell.cols ?? 1); c++) grid[r][c] ??= { cell, x, y };
      }
    });
    const cols = Math.max(...grid.map((r) => r.length));
    const style = this.ensureStyle('Table Grid', 'table');
    const para = (): XEl => this.newPara(undefined, this.track ? this.freshProps(undefined) : undefined, []);
    const trs = grid.map((row, y) => {
      const cells: XEl[] = [];
      for (let x = 0; x < cols; ) {
        const at = row[x];
        let span = 1;
        while (at && x + span < cols && row[x + span]?.cell === at.cell) span++;
        const tall = at && rows.length > at.y + 1 && (at.cell.rows ?? 1) > 1;
        const tcPr = mk('w:tcPr', {}, [
          mk('w:tcW', { 'w:w': Math.floor((5000 * span) / cols), 'w:type': 'pct' }),
          ...(span > 1 ? [mk('w:gridSpan', { 'w:val': span })] : []),
          ...(tall ? [mk('w:vMerge', at.y === y ? { 'w:val': 'restart' } : {})] : []),
        ]);
        const paras = at && at.y === y ? at.cell.paras : [];
        const ps = paras.map((block) => {
          const text = block.runs.map((r) => r.text).join('');
          const p = this.newPara(undefined, this.track ? this.freshProps(undefined) : undefined, text ? [this.track ? this.ownSeg({ w: NO_WRAP, r: { o: '<w:r>' }, t: text }) : { w: NO_WRAP, r: { o: '<w:r>' }, t: text }] : []);
          items.push({ p: p.id!, block, at: 0, whole: true });
          return p;
        });
        cells.push(mk('w:tc', {}, [tcPr, ...(ps.length ? ps : [para()])]));
        x += span;
      }
      return mk('w:tr', {}, [...(this.track ? [mk('w:trPr', {}, [mk('w:ins', this.rev())])] : []), ...cells]);
    });
    const width = Math.floor((this.textWidth() * 20) / cols);
    const tbl = mk('w:tbl', {}, [
      mk('w:tblPr', {}, [mk('w:tblStyle', { 'w:val': style }), mk('w:tblW', { 'w:w': 5000, 'w:type': 'pct' }), mk('w:tblLook', { 'w:val': '04A0' })]),
      mk('w:tblGrid', {}, Array.from({ length: cols }, () => mk('w:gridCol', { 'w:w': width }))),
      ...trs,
    ]);
    const { box } = ref;
    const at = box.k.indexOf(line);
    this.assertNoJoin(box, at);
    // Bookmarks and comments that start or end in the empty paragraph go to the next one.
    const marks = line.k.filter((k) => !(isEl(k) && k.n === 'w:pPr'));
    if (marks.some(isEl)) {
      const i = box.k.findIndex((k, n) => n > at && isEl(k) && k.n === 'w:p');
      const next = box.k[i] as XEl;
      const pPr = kid(next, 'w:pPr');
      this.splice(ref.story.path, box, i, 1, withKids(next, [...(pPr ? [pPr] : []), ...marks, ...next.k.filter((k) => k !== pPr)]));
    }
    this.splice(ref.story.path, box, at, 1, tbl);
  }

  /** Styles, lists and text formats of pasted paragraphs. `whole`: nothing of the old text is in the paragraph. */
  private pasteFormats(items: readonly { p: number; block: DocxPastePara; at: number; whole: boolean }[]): void {
    for (const { p, block, whole } of items) {
      if (!whole) continue;
      const { info } = this.para({ p, o: 0 });
      const plain = !block.list && (info.numId !== undefined || /^(heading\d|title|subtitle|quote)$/.test(this.styleKey(info.styleId)));
      const style = block.style ?? (plain || (block.list && info.numId === undefined) ? 'normal' : undefined);
      const set: DocxParaFormat = { ...(style === undefined || style === this.styleKey(info.styleId) && info.numId === undefined ? {} : { style }), ...(block.align ? { align: block.align } : {}) };
      if (Object.keys(set).length) this.paraFormat([p], set);
    }
    // Lists: bullets and numbers of one list have their own numbering, as in Word.
    for (let i = 0; i < items.length; ) {
      const run = [];
      for (; i < items.length && items[i].block.list && (!run.length || !items[i].block.list!.first); i++) if (items[i].whole) run.push(items[i]);
      if (!run.length) i++;
      for (const kind of ['bullet', 'number'] as const) {
        const ps = run.filter((x) => x.block.list!.kind === kind);
        if (!ps.length) continue;
        this.list({ kind: 'list', ps: ps.map((x) => x.p), list: kind, ...(kind === 'number' ? { start: 'new' as const } : {}) });
        for (const { p, block } of ps) {
          const { ref, info } = this.para({ p, o: 0 });
          if (info.lvl !== block.list!.level) this.setLevel(ref, info, block.list!.level);
        }
      }
    }
    let linkStyle: string | undefined;
    if (items.some(({ block }) => block.runs.some((r) => r.url && r.text))) {
      linkStyle = this.ensureStyle('Hyperlink', 'character');
      this.reindex();
    }
    // All runs of a paragraph in one pass: coloured code is one paragraph with thousands of them.
    for (const { p, block, at } of items) {
      if (!block.runs.some((r) => r.text && (r.format || r.url))) continue;
      const { ref, info } = this.para({ p, o: 0 });
      const inTable = this.inStyledTable(ref);
      const [out, , after] = this.cut(info.segs, at, at);
      let rest = after;
      for (const { text, format, url } of block.runs) {
        if (!text) continue;
        const [lead, piece, right] = this.cut(rest, 0, text.length);
        let mid = piece;
        if (format) mid = this.newRuns(mid, (pr, _link, t) => formatRun(pr, format, this.styles.under(info.styleId, this.charStyle(pr)), t, inTable));
        if (url) mid = this.linkSegs(mid, this.linkWrap(ref.story, url), linkStyle);
        out.push(...lead, ...mid);
        rest = right;
      }
      this.setPara(ref, info.pPr, [...out, ...rest]);
    }
  }

  private enterCaret: DocxPos | undefined;

  /** Enter in an empty list item leaves the list (one level per key); at the end of a heading the next paragraph is normal text. */
  private enter(ref: Ref, info: ParaInfo, o: number): boolean {
    this.enterCaret = undefined;
    if (!info.len && info.numId !== undefined && (!info.tracked || this.track)) {
      this.enterCaret = { p: ref.el.id!, o: 0 };
      if (info.lvl > 0) this.setLevel(ref, info, info.lvl - 1);
      else this.setPara(ref, this.withoutList(info), info.segs);
      return true;
    }
    const style = info.styleId === undefined ? undefined : this.styles.byId.get(info.styleId);
    const next = style?.next === undefined ? undefined : this.styles.byId.get(style.next);
    if (o !== info.len || !o || !next || next === style || next.type !== 'paragraph' || (info.tracked && !this.track) || info.numId !== undefined || info.sect) return false;
    let pPr = next.isDefault ? undefined : mk('w:pPr', {}, [mk('w:pStyle', { 'w:val': next.id })]);
    const at = ref.box.k.indexOf(ref.el);
    if (this.track) {
      // Without a paragraph after it the new one gets the old paragraph mark, with the old format as its change: a reject must find both.
      const last = !ref.box.k.slice(at + 1).some((n) => isEl(n) && n.n === 'w:p');
      const mark = kids(kid(info.pPr, 'w:rPr')).filter((k) => /^w:(ins|del)$/.test(k.n));
      pPr = last ? this.trackProps(info.pPr, pPr) : this.freshProps(pPr);
      if (last && mark.length) pPr = this.pProp(pPr, 'w:rPr', mk('w:rPr', {}, mark));
      if (last) this.setBlockProps(ref, this.freshProps(info.pPr));
    }
    const el = this.newPara(ref.el, pPr, []);
    this.splice(ref.story.path, ref.box, at + 1, 0, el);
    this.enterCaret = { p: el.id!, o: 0 };
    return true;
  }

  // ----- edits: formats -----

  /** Every editable paragraph of a range with the offsets inside it. */
  private inRange(from: DocxPos, to: DocxPos): { ref: Ref; info: ParaInfo; a: number; b: number }[] {
    const first = this.para(from).ref;
    const last = this.para(to).ref;
    if (last.at < first.at || (first === last && to.o < from.o) || first.story !== last.story) throw invalid();
    const out = [];
    for (let i = first.at; i <= last.at; i++) {
      const ref = this.paras[i];
      const info = this.info(ref.el);
      if (!ref.lock) out.push({ ref, info, a: ref === first ? from.o : 0, b: ref === last ? to.o : info.len });
    }
    if (!out.length) throw blocked(LOCKED_BLOCK);
    return out;
  }

  /** In a table with a table style: its bold, italic or strike is not known here, so "off" must be written. */
  private inStyledTable(ref: Ref): boolean {
    for (let up = ref.up; up; up = up.up) if (up.kind === 'tbl' && wval(kid(up.el, 'w:tblPr'), 'w:tblStyle')) return true;
    return false;
  }

  private format(op: Extract<DocxOp, { kind: 'format' }>): void {
    for (const { ref, info, a, b } of this.inRange(op.from, op.to)) {
      const inTable = this.inStyledTable(ref);
      this.changeRuns(ref, info, a, b, op.from.p !== op.to.p, (pr, inLink, text) => (op.clear ? clearRun(pr, inLink) : formatRun(pr, op.set!, this.styles.under(info.styleId, this.charStyle(pr)), text, inTable)));
    }
  }

  /** The pieces with other properties of their runs. */
  private newRuns(mid: readonly Seg[], change: (pr: XEl | undefined, inLink: boolean, text: string) => XEl | undefined): Seg[] {
    const texts = new Map<Run, string>();
    for (const s of mid) if (s.r && s.t) texts.set(s.r, (texts.get(s.r) ?? '') + s.t);
    const runs = new Map<Run, Run>();
    return mid.map((s): Seg => {
      if (!s.r || s.inner || (s.obj && s.obj.kind !== 'symbol') || (!s.obj && s.t === undefined)) return s;
      let r = runs.get(s.r);
      if (!r) {
        let pr = change(s.r.pr, s.w.some((x) => x.el.n === 'w:hyperlink'), texts.get(s.r) ?? '');
        if (this.track && !this.isOwn(s)) pr = this.trackRun(s.r.pr, pr);
        runs.set(s.r, (r = { o: s.r.o, pr, fresh: true }));
      }
      return { ...s, r };
    });
  }

  /** Gives the runs between two offsets of a paragraph other properties. */
  private changeRuns(ref: Ref, info: ParaInfo, a: number, b: number, several: boolean, change: (pr: XEl | undefined, inLink: boolean, text: string) => XEl | undefined): void {
    const [left, mid, right] = this.cut(info.segs, a, b);
    const next = this.newRuns(mid, change);
    // The paragraph mark too when the whole paragraph is selected (typing into an empty one, the number of a list item).
    let pPr = info.pPr;
    if (a === 0 && b === info.len && (!info.tracked || this.track) && (several || !info.len)) {
      let mark = change(kid(pPr, 'w:rPr'), false, segsText(mid));
      if (this.track) mark = this.trackRun(kid(pPr, 'w:rPr'), mark);
      pPr = this.pProp(pPr, 'w:rPr', mark ? { ...mark, n: 'w:rPr' } : null);
    }
    if (next.some((s, i) => s !== mid[i]) || pPr !== info.pPr) this.setPara(ref, pPr, [...left, ...next, ...right]);
  }

  /** Keeps the format at the start of a range for 'formatPaste'; the format of the paragraph too, when a whole one or nothing is selected. */
  private formatCopy(from: DocxPos, to: DocxPos): number {
    const { info } = this.para(from);
    const { info: end } = this.para(to);
    const one = from.p === to.p;
    const at = one && from.o === to.o ? Math.max(0, from.o - 1) : from.o;
    let o = 0;
    let run: Run | undefined;
    for (const s of info.segs) {
      if (s.t !== undefined && s.r && s.t) {
        if (!run || o <= at) run = s.r;
        if (o + s.t.length > at) break;
      }
      o += segLen(s);
    }
    const pr = run ? run.pr : this.markFormat(info);
    const link = /^(followed)?hyperlink$/i.test(this.styles.byId.get(wval(pr, 'w:rStyle') ?? '')?.name ?? '');
    const para = !one || from.o === to.o || (from.o === 0 && to.o === end.len);
    this.brush = {
      no: (this.brush?.no ?? 0) + 1,
      look: this.runLook(info, { o: '', pr }),
      pr: kids(pr).filter((k) => PAINT_RUN.has(k.n) && !(link && k.n === 'w:rStyle')),
      para,
      pPr: kids(info.pPr).filter((k) => P_ORDER.includes(k.n) && !PARA_OWN.has(k.n)),
      uses: this.sharedIds(link ? undefined : pr, para ? info.pPr : undefined),
    };
    return this.brush.no;
  }

  /** The styles and the list that these properties name and the document has. */
  private sharedIds(pr: XEl | undefined, pPr: XEl | undefined): string[] {
    const [run, para, num] = [wval(pr, 'w:rStyle'), wval(pPr, 'w:pStyle'), wval(kid(pPr, 'w:numPr'), 'w:numId')];
    return [...[run, para].filter((id) => id !== undefined && this.styles.byId.has(id)).map((id) => `style ${id}`), ...(num !== undefined && this.lists.has(num) ? [`list ${num}`] : [])];
  }

  private formatPaste(op: Extract<DocxOp, { kind: 'formatPaste' }>): void {
    const { brush } = this;
    // (an undo can take away the style or the list that came after the copy was made)
    const have = brush && this.sharedIds(mk('w:rPr', {}, brush.pr), mk('w:pPr', {}, brush.pPr));
    if (brush?.no !== op.brush || !brush.uses.every((x) => have!.includes(x))) throw blocked('This format is not there any more. Copy it again.');
    const several = op.from.p !== op.to.p;
    for (const { ref, info: old, a, b } of this.inRange(op.from, op.to)) {
      let info = old;
      if (brush.para && (op.click || several || (a === 0 && b === info.len))) {
        if (info.tracked && !this.track) throw blocked('This paragraph has a tracked change. Accept or reject it first.');
        let pPr: XEl = withKids(info.pPr ?? mk('w:pPr'), (info.pPr?.k ?? []).filter((k) => isEl(k) && (PARA_OWN.has(k.n) || !P_ORDER.includes(k.n))));
        for (const k of brush.pPr) pPr = setProp(pPr, P_ORDER, k.n, k);
        this.setPara(ref, pPr.k.length ? pPr : undefined, info.segs);
        info = this.info(ref.el);
      }
      const inTable = this.inStyledTable(ref);
      this.changeRuns(ref, info, a, b, several, (pr, inLink, text) => this.paint(brush, info, pr, inLink, text, inTable));
    }
  }

  /** The run looks like the one of the brush: its direct format is copied, and what the styles of the two places give differently is written. */
  private paint(brush: NonNullable<DocxEngine['brush']>, info: ParaInfo, pr: XEl | undefined, inLink: boolean, text: string, inTable: boolean): XEl | undefined {
    let out = clearRun(pr, inLink) ?? mk('w:rPr');
    for (const k of brush.pr) if (!inLink || !['w:rStyle', 'w:color', 'w:u'].includes(k.n)) out = setProp(out, R_ORDER, k.n, k);
    const under = this.styles.under(info.styleId, this.charStyle(out));
    const have: RunLook = { ...under, ...readRunLook(out, this.fonts) };
    const want = brush.look;
    const set: DocxFormat = {};
    if (Boolean(want.b) !== Boolean(have.b)) set.bold = Boolean(want.b);
    if (Boolean(want.i) !== Boolean(have.i)) set.italic = Boolean(want.i);
    if (Boolean(want.strike) !== Boolean(have.strike)) set.strike = Boolean(want.strike);
    if (!inLink && Boolean(want.u) !== Boolean(have.u)) set.underline = Boolean(want.u);
    if ((want.size ?? 10) !== (have.size ?? 10)) set.size = want.size ?? 10;
    if (want.font !== undefined && want.font !== have.font) set.font = want.font;
    out = formatRun(out, set, under, text, inTable) ?? mk('w:rPr');
    const put = (name: string, val: string): void => {
      out = setProp(out, R_ORDER, name, mk(name, { 'w:val': val }));
    };
    if (!inLink && (want.color ?? '') !== (have.color ?? '')) put('w:color', want.color || 'auto');
    if ((want.hl ?? '') !== (have.hl ?? '')) put('w:highlight', want.hl || 'none');
    if ((want.vert ?? '') !== (have.vert ?? '')) put('w:vertAlign', want.vert ? `${want.vert}script` : 'baseline');
    for (const key of ['caps', 'smallCaps'] as const) if (Boolean(want[key]) !== Boolean(have[key])) put(`w:${key}`, want[key] ? '1' : '0');
    return out.k.length ? out : undefined;
  }

  /** Is the text at an offset Turkish or Azerbaijani? There "i" and "\u0131" are two letters. */
  private isTurkic(info: ParaInfo, at: number): boolean {
    let o = 0;
    const seg = info.segs.find((s) => (o += segLen(s)) > at && s.t !== undefined && s.r);
    const base = kid(kid(kid(this.rootFor('styles').root, 'w:docDefaults'), 'w:rPrDefault'), 'w:rPr');
    return /^(tr|az)\b/i.test(attr(kid(seg?.r?.pr, 'w:lang') ?? kid(base, 'w:lang'), 'w:val') ?? '');
  }

  private changeCase(op: Extract<DocxOp, { kind: 'case' }>): void {
    for (const { ref, info, a, b } of this.inRange(op.from, op.to)) {
      const text = segsText(info.segs);
      const now = caseOf(text, a, b, op.mode, this.isTurkic(info, a));
      if (now === text) continue;
      let o = 0;
      if (this.track) {
        const [left, mid, right] = this.cut(info.segs, a, b);
        o = a;
        const next = mid.flatMap((s): Seg[] => {
          const t = now.slice(o, (o += segLen(s)));
          if (s.t === undefined || !s.r || t === s.t) return [s];
          return this.isOwn(s) ? [{ w: s.w, r: s.r, t }] : [this.ownSeg({ w: s.w, r: s.r, t }), ...this.deleted([s])];
        });
        this.setPara(ref, info.pPr, this.joinDeleted([...left, ...next, ...right]));
        continue;
      }
      const segs = info.segs.map((s): Seg => {
        const t = now.slice(o, (o += segLen(s)));
        return s.t === undefined || !s.r || t === s.t ? s : { w: s.w, r: s.r, t };
      });
      this.setPara(ref, info.pPr, segs);
    }
  }

  private listed(ps: readonly number[]): { ref: Ref; info: ParaInfo }[] {
    const all = [...new Set(ps)].map((p) => this.para({ p, o: 0 })).sort((x, y) => x.ref.at - y.ref.at);
    const free = all.filter((x) => !x.ref.lock);
    if (!free.length) throw blocked(LOCKED_BLOCK);
    if (!this.track && free.some((x) => x.info.tracked)) throw blocked('This paragraph has a tracked change. Accept or reject it first.');
    return free;
  }

  private paraFormat(ps: readonly number[], set: DocxParaFormat): void {
    let styleId: string | undefined;
    if (set.style !== undefined && set.style !== 'normal') {
      if (set.style in STYLE_KEYS) styleId = this.ensureStyle(STYLE_KEYS[set.style]);
      else if (this.styles.byId.get(set.style)?.type === 'paragraph') styleId = set.style;
      else throw invalid();
    }
    for (const { ref } of this.listed(ps)) {
      const info = this.info(ref.el); // (again: a new style clears the cache)
      let pPr = info.pPr;
      const put = (name: string, el: XEl | null): void => {
        pPr = this.pProp(pPr, name, el);
      };
      if (set.style !== undefined) {
        put('w:pStyle', styleId === undefined || this.styles.byId.get(styleId)!.isDefault ? null : mk('w:pStyle', { 'w:val': styleId }));
        if (kid(pPr, 'w:numPr')) {
          put('w:numPr', null);
          put('w:ind', null);
        }
      }
      const id = wval(pPr, 'w:pStyle') ?? this.styles.defaultPara?.id;
      const under: ParaLook = { ...this.styles.defaults.para, ...this.styles.look(id).para };
      if (set.align !== undefined) {
        const bidi = info.look.bidi ?? false;
        const jc = set.align === null ? null : set.align === 'justify' ? 'both' : set.align === 'center' ? 'center' : (set.align === 'right') !== bidi ? 'right' : 'left';
        put('w:jc', jc === null || (jc === 'left' && under.jc === undefined) || jc === under.jc ? null : mk('w:jc', { 'w:val': jc }));
      }
      const twips = (v: number): string => String(Math.round(v * 20));
      const tune = (name: string, attrs: Record<string, string | null>): void => {
        const next = withAttrs(kid(pPr, name) ?? mk(name), attrs);
        put(name, /\sw:/.test(next.o) ? next : null);
      };
      if (set.indentBy !== undefined) {
        if (info.numId !== undefined && set.style === undefined) {
          const lvl = Math.min(8, Math.max(0, info.lvl + set.indentBy));
          if (lvl !== info.lvl) this.setLevel(ref, { ...info, pPr }, lvl);
          continue;
        }
        const left = Math.max(0, (Math.round((info.look.left ?? 0) / 36 + set.indentBy * 0.51)) * 36);
        tune('w:ind', { 'w:left': twips(left), 'w:start': null, 'w:leftChars': null, 'w:startChars': null });
      }
      if (set.indentLeft !== undefined) tune('w:ind', { 'w:left': set.indentLeft === null ? null : twips(set.indentLeft), 'w:start': null, 'w:leftChars': null, 'w:startChars': null });
      if (set.indentRight !== undefined) tune('w:ind', { 'w:right': set.indentRight === null ? null : twips(set.indentRight), 'w:end': null, 'w:rightChars': null, 'w:endChars': null });
      if (set.indentFirst !== undefined) {
        const v = set.indentFirst;
        tune('w:ind', { 'w:firstLine': v !== null && v >= 0 ? twips(v) : null, 'w:hanging': v !== null && v < 0 ? twips(-v) : null, 'w:firstLineChars': null, 'w:hangingChars': null });
      }
      if (set.before !== undefined) tune('w:spacing', { 'w:before': set.before === null ? null : twips(set.before), 'w:beforeAutospacing': null, 'w:beforeLines': null });
      if (set.after !== undefined) tune('w:spacing', { 'w:after': set.after === null ? null : twips(set.after), 'w:afterAutospacing': null, 'w:afterLines': null });
      if (set.line !== undefined) tune('w:spacing', { 'w:line': set.line === null ? null : String(Math.round(set.line * 240)), 'w:lineRule': set.line === null ? null : 'auto' });
      if (pPr !== info.pPr) this.setPara(ref, pPr, info.segs);
    }
  }

  // ----- edits: lists -----

  private setLevel(ref: Ref, info: ParaInfo, lvl: number): void {
    if (!this.lists.get(info.numId!)?.levels[lvl]) return;
    const pPr = this.pProp(this.pProp(info.pPr, 'w:numPr', mk('w:numPr', {}, [mk('w:ilvl', { 'w:val': lvl }), mk('w:numId', { 'w:val': info.numId! })])), 'w:ind', null);
    this.setPara(ref, pPr, info.segs);
  }

  private withoutList(info: ParaInfo): XEl | undefined {
    let pPr = info.pPr;
    if (wval(pPr, 'w:pStyle') !== undefined && this.styles.byId.get(wval(pPr, 'w:pStyle')!)?.name.toLowerCase() === 'list paragraph') pPr = this.pProp(pPr, 'w:pStyle', null);
    const fromStyle = this.styles.look(wval(pPr, 'w:pStyle') ?? this.styles.defaultPara?.id).para.numId;
    pPr = this.pProp(pPr, 'w:numPr', fromStyle && fromStyle !== '0' ? mk('w:numPr', {}, [mk('w:numId', { 'w:val': 0 })]) : null);
    return this.pProp(pPr, 'w:ind', null);
  }

  private list(op: Extract<DocxOp, { kind: 'list' }>): void {
    const targets = this.listed(op.ps);
    if (op.list === 'none') {
      for (const { ref, info } of targets) if (info.numId !== undefined) this.setPara(ref, this.withoutList(info), info.segs);
      return;
    }
    const kindOf = (id: string | undefined): string | undefined => {
      const level = id === undefined ? undefined : this.lists.get(id)?.levels[0];
      return level && (level.fmt === 'bullet' ? 'bullet' : 'number');
    };
    // The list right above goes on; else a bullet list of the document is used again, and numbers start a new list.
    const first = targets[0].ref;
    const above = this.paras[first.at - 1];
    const aboveId = above && above.box === first.box && !above.lock ? this.info(above.el).numId : undefined;
    let numId = op.start !== 'new' && kindOf(aboveId) === op.list ? aboveId : undefined;
    if (!numId && op.start === 'continue') {
      for (let i = first.at - 1; i >= 0 && !numId; i--) {
        const id = this.info(this.paras[i].el).numId;
        if (this.paras[i].story === first.story && kindOf(id) === op.list) numId = id;
      }
    }
    if (!numId && op.list === 'bullet') numId = [...this.lists].find(([id, n]) => kindOf(id) === 'bullet' && n.levels.every((l) => l && l.fmt === 'bullet' && l.style === undefined) && n.levels.length === 9)?.[0];
    numId ??= this.ensureList(op.list);
    const listStyle = this.ensureStyle('List Paragraph');
    for (const { ref } of targets) {
      const info = this.info(ref.el);
      let pPr = info.pPr;
      if (!kid(pPr, 'w:pStyle')) pPr = this.pProp(pPr, 'w:pStyle', mk('w:pStyle', { 'w:val': listStyle }));
      const lvl = info.numId === undefined ? 0 : info.lvl;
      pPr = this.pProp(pPr, 'w:numPr', mk('w:numPr', {}, [mk('w:ilvl', { 'w:val': this.lists.get(numId)!.levels[lvl] ? lvl : 0 }), mk('w:numId', { 'w:val': numId })]));
      this.setPara(ref, this.pProp(pPr, 'w:ind', null), info.segs);
    }
  }

  // ----- find -----

  private matches(q: { find: string; matchCase?: boolean; wholeWord?: boolean }, max: number): { ref: Ref; from: number; to: number }[] {
    const source = q.find.replace(/[.*+?^${}()|[\]\\]/g, '\\$&').replace(/ /g, '[ \\u00a0]');
    const re = new RegExp(q.wholeWord ? `(?<![\\p{L}\\p{N}_])${source}(?![\\p{L}\\p{N}_])` : source, q.matchCase ? 'gu' : 'giu');
    const out: { ref: Ref; from: number; to: number }[] = [];
    for (const ref of this.paras) {
      if (ref.lock) continue;
      const text = segsText(this.info(ref.el).segs);
      for (const m of text.matchAll(re)) {
        if (out.length >= max) return out;
        out.push({ ref, from: m.index, to: m.index + m[0].length });
      }
    }
    return out;
  }

  private replaceAll(op: Extract<DocxOp, { kind: 'replaceAll' }>): DocxPos | undefined {
    const byPara = new Map<Ref, [number, number][]>();
    for (const m of this.matches(op, Infinity)) (byPara.get(m.ref) ?? byPara.set(m.ref, []).get(m.ref)!).push([m.from, m.to]);
    let caret: DocxPos | undefined;
    for (const [ref, list] of byPara) {
      const info = this.info(ref.el);
      // One pass from left to right (a paragraph can have thousands of matches).
      const { segs } = info;
      const out: Seg[] = [];
      let prev: Seg | undefined; // the last piece with text in `out`
      let i = 0;
      let at = 0; // where segs[i] starts
      let used = 0; // letters of segs[i] that are done
      const take = (end: number): Seg => {
        const s = segs[i];
        const len = segLen(s);
        const piece = !used && end >= at + len ? s : { w: s.w, r: s.r, t: s.t!.slice(used, end - at) };
        if (end < at + len) used = end - at;
        else {
          i++;
          at += len;
          used = 0;
        }
        return piece;
      };
      const keep = (s: Seg): void => {
        out.push(s);
        if (segLen(s)) prev = s;
      };
      let grown = 0;
      for (const [from, to] of list) {
        while (at + used < from || !segLen(segs[i])) keep(take(from));
        const mid: Seg[] = [];
        while (at + used < to) mid.push(take(to));
        if (op.replace) {
          let n = i;
          while (n < segs.length && !segLen(segs[n])) n++;
          keep(this.newText(info, prev ? [prev] : [], n < segs.length ? [segs[n]] : [], mid.find((s) => s.t !== undefined && s.r), op.replace));
        }
        const gone = this.track ? this.deleted(mid) : this.drop(mid);
        out.push(...gone);
        grown += op.replace.length - (to - from) + segsLen(gone);
        if (!caret || caret.p === ref.el.id) caret = { p: ref.el.id!, o: to + grown };
      }
      while (i < segs.length) keep(take(Infinity));
      this.setPara(ref, info.pPr, this.track ? this.joinDeleted(out) : out);
    }
    return this.track ? undefined : caret;
  }

  // ----- edits: tables -----

  private tableInsert(op: Extract<DocxOp, { kind: 'tableInsert' }>): DocxPos {
    const { ref, info } = this.editable(op.at);
    const style = this.ensureStyle('Table Grid', 'table');
    const width = Math.floor((this.textWidth() * 20) / op.cols);
    const cell = (): XEl => mk('w:tc', {}, [mk('w:tcPr', {}, [mk('w:tcW', { 'w:w': Math.floor(5000 / op.cols), 'w:type': 'pct' })]), this.newPara(undefined, this.track ? this.freshProps(undefined) : undefined, [])]);
    const cols = Array.from({ length: op.cols }, () => mk('w:gridCol', { 'w:w': width }));
    const rowPr = this.track ? [mk('w:trPr', {}, [mk('w:ins', this.rev())])] : [];
    const rows = Array.from({ length: op.rows }, () => mk('w:tr', {}, [...rowPr, ...Array.from({ length: op.cols }, cell)]));
    const tbl = mk('w:tbl', {}, [
      mk('w:tblPr', {}, [mk('w:tblStyle', { 'w:val': style }), mk('w:tblW', { 'w:w': 5000, 'w:type': 'pct' }), mk('w:tblLook', { 'w:val': '04A0' })]),
      mk('w:tblGrid', {}, cols),
      ...rows,
    ]);
    this.insertBlock(ref, info, tbl);
    return { p: (kid(kid(rows[0], 'w:tc'), 'w:p') as XEl).id!, o: 0 };
  }

  /** A table or another special block at `at` would stand between a text and the paragraph that it joins when a tracked change is settled. */
  private assertNoJoin(box: XEl, at: number): void {
    const gone = this.track ? ['w:del', 'w:moveFrom'] : ['w:ins', 'w:del', 'w:moveFrom', 'w:moveTo']; // (with the switch on a reject takes the block away)
    for (let i = at - 1; i >= 0; i--) {
      const prev = box.k[i];
      if (!isEl(prev) || MARKS.has(prev.n)) continue;
      const pPr = kid(prev, 'w:pPr');
      if (prev.n !== 'w:p' || kid(pPr, 'w:sectPr') || !kids(kid(pPr, 'w:rPr')).some((k) => gone.includes(k.n))) return;
      if (kids(prev).some((k) => k !== pPr)) throw blocked('The end of the paragraph before this place is a tracked change. Accept or reject it first, or choose another place.');
    }
  }

  /** Puts a block after a paragraph (before it when it is empty); a paragraph always follows. */
  private insertBlock(ref: Ref, info: ParaInfo, block: XEl): void {
    const box = ref.box;
    const at = box.k.indexOf(ref.el);
    const above = !info.len && info.numId === undefined;
    if (block.n !== 'w:p') this.assertNoJoin(box, above ? at : at + 1);
    if (above) {
      this.splice(ref.story.path, box, at, 0, block);
      return;
    }
    const after = box.k.slice(at + 1).find((n) => isEl(n) && !MARKS.has(n.n));
    const last = !isEl(after) || (after.n !== 'w:p' && after.n !== 'w:sdt');
    const more = last || (block.n === 'w:tbl' && after.n === 'w:tbl');
    if (this.track && more) {
      // The paragraph after the block gets the old paragraph mark: rejected, nothing is left over.
      this.setBlockProps(ref, this.freshProps(info.pPr));
      this.splice(ref.story.path, box, at + 1, 0, block, this.newPara(undefined, info.pPr, []));
      return;
    }
    this.splice(ref.story.path, box, at + 1, 0, block, ...(more ? [this.newPara(undefined, undefined, [])] : []));
  }

  private tableEdit(op: Extract<DocxOp, { kind: 'tableEdit' }>): DocxPos | undefined {
    const cell = this.refs.get(op.cell);
    if (cell?.kind !== 'tc') throw invalid();
    const row = cell.up!;
    const table = row.up!;
    const path = cell.story.path;
    const tbl = table.el;
    if (table.lock || cell.lock) throw blocked(LOCKED_BLOCK);
    if (this.track && /^col/.test(op.what)) throw blocked(NOT_TRACKED);
    if (this.track && (op.what === 'tableDelete' || op.what === 'rowDelete')) {
      const rows = op.what === 'tableDelete' ? table.sub : [row];
      const own = rows.every((r) => this.isOwnMark(rowMark(r.el)));
      if (own && rows.length === table.sub.length) return this.removeTable(table);
      if (!own) {
        for (const r of rows) if (r.box !== tbl || r.lock) throw blocked(LOCKED_BLOCK);
        for (const r of rows) this.trackRowDelete(path, r);
        return undefined;
      }
    }
    if (op.what === 'tableDelete') return this.removeTable(table);
    this.assertCells(table);
    const grid = readGrid(table.sub.map((r) => r.el), tbl);
    const y = table.sub.indexOf(row);
    const here = grid.rows[y].find((c) => c.tc === cell.el)!;
    const caretIn = (tr: XEl | undefined, from: number): DocxPos | undefined => {
      const c = tr && (readGrid([tr]).rows[0].filter((x) => x.from <= from).pop() ?? readGrid([tr]).rows[0][0]);
      const p = c && kids(c.tc, 'w:p')[0];
      return p ? { p: this.idOf(p), o: 0 } : undefined;
    };
    const blank = (from: XEl, tcPr: XEl | undefined): XEl => this.blankCell(from, tcPr);

    if (op.what === 'rowBefore' || op.what === 'rowAfter') {
      const next = op.what === 'rowBefore' ? y : y + 1;
      const cells = grid.rows[y].map((c) => {
        const tcPr = kid(c.tc, 'w:tcPr');
        // Inside a merged block the new cell belongs to it; at its edge it is a normal cell.
        const inside = op.what === 'rowBefore' ? c.merge === 'more' : Boolean(c.merge) && Boolean(grid.rows[y + 1]?.some((d) => d.merge === 'more' && d.from === c.from));
        return blank(c.tc, tcPr && setProp(tcPr, TC_ORDER, 'w:vMerge', inside ? mk('w:vMerge') : null));
      });
      let trPr = kid(row.el, 'w:trPr');
      if (trPr) for (const n of ['w:tblHeader', 'w:cnfStyle']) trPr = setProp(trPr, TR_ORDER, n, null);
      if (this.track) trPr = setProp(setProp(trPr ?? mk('w:trPr'), TR_ORDER, 'w:del', null), TR_ORDER, 'w:ins', mk('w:ins', this.rev()));
      const ex = kid(row.el, 'w:tblPrEx');
      const tr = mk('w:tr', {}, [...(ex ? [ex] : []), ...(trPr?.k.length ? [trPr] : []), ...cells]);
      const at = next < table.sub.length ? tbl.k.indexOf(table.sub[next].el) : tbl.k.indexOf(table.sub[table.sub.length - 1].el) + 1;
      this.splice(path, tbl, at, 0, tr);
      return caretIn(tr, here.from);
    }

    if (op.what === 'rowDelete') {
      if (table.sub.length === 1) return this.removeTable(table);
      this.assertRemovable([row]);
      // The next row takes over a merged cell that starts in this row (its text goes with the row).
      for (const c of grid.rows[y]) {
        const below = c.merge === 'start' ? grid.rows[y + 1]?.find((d) => d.merge === 'more' && d.from === c.from) : undefined;
        if (!below) continue;
        const more = grid.rows[y + 2]?.some((d) => d.merge === 'more' && d.from === c.from);
        const old = kid(below.tc, 'w:tcPr')!;
        this.splice(path, below.tc, below.tc.k.indexOf(old), 1, setProp(old, TC_ORDER, 'w:vMerge', more ? mk('w:vMerge', { 'w:val': 'restart' }) : null));
      }
      this.splice(path, tbl, tbl.k.indexOf(row.el), 1);
      return caretIn((table.sub[y + 1] ?? table.sub[y - 1]).el, here.from);
    }

    // Columns. `edge` = grid column where the new one starts / the one to delete.
    const adding = op.what !== 'colDelete';
    const edge = op.what === 'colAfter' ? here.from + here.span : here.from;
    if (!adding && grid.widths.length <= here.span) return this.removeTable(table);
    if (adding && grid.widths.length >= 63) throw blocked('A Word table can have 63 columns at most.');
    if (table.sub.some((r) => kids(kid(r.el, 'w:trPr')).some((k) => k.n === 'w:gridBefore' || k.n === 'w:gridAfter'))) throw blocked('The rows of this table start or end at different places, so its columns cannot be changed here.');
    const lost = adding ? 0 : here.span;
    if (!adding) {
      const dead = table.sub.flatMap((r, i) => r.sub.filter((_, x) => grid.rows[i][x].from >= edge && grid.rows[i][x].from + grid.rows[i][x].span <= edge + lost));
      if (table.sub.some((r) => r.sub.length > 0 && r.sub.every((c) => dead.includes(c)))) throw blocked('A row of this table would lose all its cells. Delete the row first.');
      this.assertRemovable(dead);
    }
    const total = grid.widths.reduce((n, w) => n + w, 0);
    let widths = grid.widths.slice();
    if (adding) widths.splice(edge, 0, widths[op.what === 'colAfter' ? edge - 1 : edge] ?? 0);
    else widths.splice(edge, lost);
    const sum = widths.reduce((n, w) => n + w, 0);
    if (sum > 0) widths = widths.map((w) => Math.max(1, Math.round((w * total) / sum)));
    let caret: DocxPos | undefined;
    table.sub.forEach((r, i) => {
      const cells: { tc: XEl; from: number; span: number; fresh?: boolean }[] = [];
      let done = !adding;
      for (const c of grid.rows[i]) {
        if (adding && !done && c.from >= edge) {
          cells.push(this.newCell(c, edge, blank));
          done = true;
        }
        if (adding) {
          const inside = c.from < edge && c.from + c.span > edge;
          if (inside) done = true;
          cells.push({ tc: c.tc, from: c.from >= edge ? c.from + 1 : c.from, span: inside ? c.span + 1 : c.span });
        } else {
          const cut = Math.max(0, Math.min(c.from + c.span, edge + lost) - Math.max(c.from, edge));
          if (cut === c.span) continue;
          cells.push({ tc: c.tc, from: c.from > edge ? Math.max(edge, c.from - lost) : c.from, span: c.span - cut });
        }
      }
      if (!done && (grid.rows[i][grid.rows[i].length - 1]?.from ?? 0) + (grid.rows[i][grid.rows[i].length - 1]?.span ?? 0) === edge) cells.push(this.newCell(grid.rows[i][grid.rows[i].length - 1], edge, blank));
      const next = cells.map(({ tc, from, span, fresh }) => {
        const tcPr = this.sizeCell(kid(tc, 'w:tcPr') ?? mk('w:tcPr'), widths, from, span);
        const before = kid(tc, 'w:tcPr');
        if (!fresh) this.setTcPr(path, tc, tcPr);
        else tc.k = [tcPr, ...tc.k.filter((k) => k !== before)];
        if (fresh && i === y) caret = { p: kids(tc, 'w:p')[0].id!, o: 0 };
        return tc;
      });
      // The cells of the row again, with everything that is not a cell in its place.
      const tr = r.el;
      const at = tr.k.findIndex((k) => isEl(k) && k.n === 'w:tc');
      const end = tr.k.length - [...tr.k].reverse().findIndex((k) => isEl(k) && k.n === 'w:tc');
      const others = tr.k.slice(at, end).filter((k) => !(isEl(k) && k.n === 'w:tc') && typeof k !== 'string');
      this.splice(path, tr, at, end - at, ...others, ...next);
    });
    const oldGrid = kid(tbl, 'w:tblGrid');
    const newGrid = mk('w:tblGrid', {}, widths.map((w) => mk('w:gridCol', w ? { 'w:w': w } : {})));
    if (oldGrid) this.splice(path, tbl, tbl.k.indexOf(oldGrid), 1, newGrid);
    return caret ?? caretIn(row.el, Math.max(0, edge - 1));
  }

  /** Refuses a table whose cells cannot be changed safely. */
  private assertCells(table: Ref): void {
    const tbl = table.el;
    if (table.lock) throw blocked(LOCKED_BLOCK);
    if (table.sub.some((r) => r.box !== tbl || r.lock || r.sub.some((c) => c.box !== r.el || c.lock))) throw blocked('This table has content controls around rows or cells, so its rows, columns and cells cannot be changed here.');
    if (table.sub.some((r) => kids(kid(r.el, 'w:trPr')).some((k) => TRACK_RE.test(k.n) && !(this.track && /^w:(ins|del)$/.test(k.n))) || r.sub.some((c) => kids(kid(c.el, 'w:tcPr')).some((k) => TRACK_RE.test(k.n) || k.n === 'w:hMerge'))) || kid(kid(tbl, 'w:tblPr'), 'w:tblPrChange') || kid(kid(tbl, 'w:tblGrid'), 'w:tblGridChange')) {
      throw blocked('This table has tracked changes or an old kind of merged cells, so its rows, columns and cells cannot be changed here.');
    }
  }

  /** An empty cell with the paragraph format of another one. */
  private blankCell(from: XEl, tcPr: XEl | undefined): XEl {
    const p = kids(from, 'w:p')[0];
    let pPr = p && this.info(p).pPr;
    if (pPr) pPr = this.pProp(this.pProp(this.pProp(pPr, 'w:sectPr', null), 'w:numPr', null), 'w:pPrChange', null);
    const run = p && this.info(p).segs.find((s) => s.t !== undefined && s.r)?.r;
    pPr = this.withMark(pPr, run?.pr);
    return mk('w:tc', {}, [...(tcPr ? [tcPr] : []), this.newPara(undefined, this.track ? this.freshProps(pPr) : pPr, [])]);
  }

  /** The width and the span of a cell on the columns of the table. */
  private sizeCell(tcPr: XEl, widths: readonly number[], from: number, span: number): XEl {
    const w = widths.slice(from, from + span).reduce((n, x) => n + x, 0);
    const old = kid(tcPr, 'w:tcW');
    const type = attr(old, 'w:type') ?? 'dxa';
    let out = tcPr;
    if (w > 0 && old && (type === 'dxa' || type === 'pct')) {
      const all = widths.reduce((n, x) => n + x, 0);
      out = setProp(out, TC_ORDER, 'w:tcW', mk('w:tcW', type === 'dxa' ? { 'w:w': w, 'w:type': 'dxa' } : { 'w:w': Math.round((5000 * w) / all), 'w:type': 'pct' }));
    }
    return setProp(out, TC_ORDER, 'w:gridSpan', span > 1 ? mk('w:gridSpan', { 'w:val': span }) : null);
  }

  private setTcPr(path: string, tc: XEl, tcPr: XEl): void {
    const before = kid(tc, 'w:tcPr');
    if (before) this.splice(path, tc, tc.k.indexOf(before), 1, tcPr);
    else if (tcPr.k.length) this.splice(path, tc, 0, 0, tcPr);
  }

  /** The block of cells that a selection covers, in the innermost table around both of its ends. It grows until it cuts no merged cell. */
  private cellArea(from: DocxPos, to: DocxPos): CellArea | undefined {
    const first = this.para(from).ref;
    let last = this.para(to).ref;
    if (last.at < first.at || first.story !== last.story) return undefined;
    // Up to the start of a text in another cell (a triple click): nothing of that cell is selected.
    if (!to.o && last.at > first.at && last.up !== first.up && this.info(last.el).len) last = this.paras[last.at - 1];
    const cellsOver = (ref: Ref): Map<Ref, Ref> => {
      const out = new Map<Ref, Ref>();
      for (let up = ref.up; up; up = up.up) if (up.kind === 'tc') out.set(up.up!.up!, up);
      return out;
    };
    const [a, b] = [cellsOver(first), cellsOver(last)];
    const table = [...a.keys()].find((t) => b.has(t));
    if (!table) return undefined;
    const grid = readGrid(table.sub.map((r) => r.el), table.el);
    const area: CellArea = { table, grid, y0: Infinity, y1: 0, x0: Infinity, x1: 0 };
    const take = (y0: number, y1: number, x0: number, x1: number): void => {
      area.y0 = Math.min(area.y0, y0);
      area.y1 = Math.max(area.y1, y1);
      area.x0 = Math.min(area.x0, x0);
      area.x1 = Math.max(area.x1, x1);
    };
    for (const cell of [a.get(table)!, b.get(table)!]) {
      const y = table.sub.indexOf(cell.up!);
      const c = grid.rows[y].find((x) => x.tc === cell.el)!;
      take(y, y, c.from, c.from + c.span - 1);
    }
    for (let size = -1; size !== (area.y1 - area.y0 + 1) * (area.x1 - area.x0 + 1); ) {
      size = (area.y1 - area.y0 + 1) * (area.x1 - area.x0 + 1);
      grid.rows.forEach((row, y) => {
        for (const c of row) {
          if (c.merge === 'more') continue;
          const [bottom, right] = [y + rowsOf(grid, y, c) - 1, c.from + c.span - 1];
          if (y <= area.y1 && bottom >= area.y0 && c.from <= area.x1 && right >= area.x0) take(y, bottom, c.from, right);
        }
      });
    }
    return area;
  }

  /** The cells of an op, checked. */
  private cellsFor(op: { from: DocxPos; to: DocxPos }): CellArea {
    const area = this.cellArea(op.from, op.to);
    if (!area) throw invalid('Click into a table, or select cells of one table.');
    this.assertCells(area.table);
    return area;
  }

  /** The marks of a table must stay in order when content moves to another cell. */
  private checkMoved(before: string, tbl: XEl): void {
    try {
      checkMarks(before, xmlOf(tbl), 'the table');
    } catch {
      throw blocked('A bookmark or a comment starts in one of these cells and ends in another one, so they cannot be merged here.');
    }
  }

  private cellMerge(op: Extract<DocxOp, { kind: 'cellMerge' }>): DocxPos {
    const { table, grid, y0, y1, x0, x1 } = this.cellsFor(op);
    const tbl = table.el;
    const { path } = table.story;
    const rows = grid.rows.slice(y0, y1 + 1).map((row) => row.filter((c) => c.from >= x0 && c.from <= x1));
    const all = rows.flat();
    if (all.filter((c) => c.merge !== 'more').length < 2) throw invalid('Select two or more cells to merge.');
    if (rows.some((row) => !row.length || row[0].from !== x0 || row[row.length - 1].from + row[row.length - 1].span !== x1 + 1)) throw blocked('The rows of this selection start or end at different places, so these cells cannot be merged.');
    if (all.some((c) => fieldBalance(c.tc).some((n) => n !== 0))) throw blocked('A field (for example a table of contents) goes over several of these cells, so they cannot be merged here.');
    const before = xmlOf(tbl);
    const inside = (tc: XEl): XNode[] => tc.k.filter((k) => !(isEl(k) && k.n === 'w:tcPr'));
    // An empty cell gives nothing; every other content moves into the first cell, row by row.
    const empty = (tc: XEl): boolean => {
      const list = inside(tc).filter((k) => isEl(k) || k.trim());
      const p = list[0];
      if (list.length !== 1 || !isEl(p) || p.n !== 'w:p') return false;
      const info = this.info(p);
      return !info.len && !info.tracked && !this.drop(info.segs).length;
    };
    const content = all.filter((c) => !empty(c.tc)).flatMap((c) => inside(c.tc));
    let first: XEl | undefined;
    rows.forEach((row, i) => {
      const { tc } = row[0];
      const end = row[row.length - 1].tc;
      let tcPr = this.sizeCell(kid(tc, 'w:tcPr') ?? mk('w:tcPr'), grid.widths, x0, x1 - x0 + 1);
      tcPr = setProp(tcPr, TC_ORDER, 'w:vMerge', y1 > y0 ? mk('w:vMerge', i ? {} : { 'w:val': 'restart' }) : null);
      if (end !== tc) {
        const right = borderOf(kid(kid(end, 'w:tcPr'), 'w:tcBorders'), 'right');
        if (right || kid(tcPr, 'w:tcBorders')) tcPr = withLine(tcPr, 'right', right ?? null);
      }
      const next = withKids(tc, [tcPr, ...(i ? [this.newPara(undefined, undefined, [])] : content.length ? content : inside(tc))]);
      first ??= next;
      const tr = table.sub[y0 + i].el;
      const [at, to] = [tr.k.indexOf(tc), tr.k.indexOf(end)];
      this.splice(path, tr, at, to - at + 1, ...tr.k.slice(at, to + 1).filter((k) => isEl(k) && k.n !== 'w:tc'), next);
    });
    this.checkMoved(before, tbl);
    return { p: this.idOf(findEl(first!, (e) => e.n === 'w:p')!), o: 0 };
  }

  private cellSplit(op: Extract<DocxOp, { kind: 'cellSplit' }>): DocxPos | undefined {
    const { table, grid, y0, y1, x0, x1 } = this.cellsFor(op);
    const tbl = table.el;
    const { path } = table.story;
    const [height, width] = [y1 - y0 + 1, x1 - x0 + 1];
    const block = grid.rows.slice(y0, y1 + 1).map((row) => row.filter((c) => c.from >= x0 && c.from <= x1));
    if (block[0].length !== 1 || rowsOf(grid, y0, block[0][0]) !== height) throw invalid('Click into one cell to split it.');
    if (block.some((row) => row.length !== 1 || row[0].from !== x0 || row[0].span !== width)) throw blocked('The parts of this merged cell have different widths, so it cannot be split here.');
    if (op.rows === 1 && op.cols === 1) throw invalid('Type 2 or more columns or rows.');
    // `n` lines cut into `into` pieces (at least one piece each), or put together into `into` groups: the first line of each group.
    const share = (n: number, into: number): number[] => Array.from({ length: n }, (_, i) => Math.floor(((i + 1) * into) / n) - Math.floor((i * into) / n));
    const groups = (n: number, into: number): number[] => Array.from({ length: into }, (_, i) => Math.floor((i * n) / into));
    const newCols = op.cols > width;
    if (newCols && table.sub.some((r) => kids(kid(r.el, 'w:trPr')).some((k) => k.n === 'w:gridBefore' || k.n === 'w:gridAfter'))) throw blocked('The rows of this table start or end at different places, so new columns cannot be made here.');
    if (grid.widths.length + op.cols - width > 63 && newCols) throw blocked('A Word table can have 63 columns at most.');
    const colParts = grid.widths.map((_, x) => (newCols && x >= x0 && x <= x1 ? share(width, op.cols)[x - x0] : 1));
    const widths = grid.widths.flatMap((w, x) => Array.from({ length: colParts[x] }, (_, i) => Math.floor(((i + 1) * w) / colParts[x]) - Math.floor((i * w) / colParts[x])));
    const place = [0];
    for (const n of colParts) place.push(place[place.length - 1] + n);
    const colAt = newCols ? groups(op.cols, op.cols) : groups(width, op.cols);
    const spanAt = (j: number): number => (colAt[j + 1] ?? (newCols ? op.cols : width)) - colAt[j];
    const newRows = op.rows > height;
    const rowParts = newRows ? share(height, op.rows) : Array.from({ length: height }, () => 1);
    const rowAt = groups(height, newRows ? height : op.rows);

    grid.rows.forEach((row, y) => {
      const mine = y >= y0 && y <= y1;
      if (!mine && !newCols) return;
      const parts = mine ? rowParts[y - y0] : 1;
      const made: XEl[][] = Array.from({ length: parts }, () => []);
      const cell = (c: GridCell, q: number, j: number, from: number, span: number, vMerge: XEl | null | undefined): void => {
        let tcPr = kid(c.tc, 'w:tcPr') ?? mk('w:tcPr');
        if (vMerge !== undefined) tcPr = setProp(tcPr, TC_ORDER, 'w:vMerge', vMerge);
        if (span !== c.span || newCols) tcPr = this.sizeCell(tcPr, widths, from, span);
        if (q || j) made[q].push(this.blankCell(c.tc, tcPr));
        else {
          if (tcPr !== kid(c.tc, 'w:tcPr')) this.setTcPr(path, c.tc, tcPr);
          made[q].push(c.tc);
        }
      };
      const start = mk('w:vMerge', { 'w:val': 'restart' });
      for (const c of row) {
        for (let q = 0; q < parts; q++) {
          if (!mine || c.from !== x0) {
            const from = place[c.from];
            cell(c, q, 0, from, (place[c.from + c.span] ?? from + c.span) - from, parts === 1 || (!q && c.merge === 'more') ? undefined : q ? mk('w:vMerge') : start);
            continue;
          }
          const group = newRows ? -1 : rowAt.indexOf(y - y0);
          const last = newRows || (group >= 0 && (rowAt[group + 1] ?? height) === y - y0 + 1);
          for (let j = 0; j < op.cols; j++) cell(c, q, j, place[x0] + colAt[j], spanAt(j), last ? null : group >= 0 ? start : mk('w:vMerge'));
        }
      }
      const tr = table.sub[y].el;
      // The height of the row is shared too.
      let trPr = kid(tr, 'w:trPr');
      const size = kid(trPr, 'w:trHeight');
      const high = int(attr(size, 'w:val'));
      if (parts > 1 && trPr && size && high) {
        const next = setProp(trPr, TR_ORDER, 'w:trHeight', withAttrs(size, { 'w:val': String(Math.max(1, Math.round(high / parts))) }));
        this.splice(path, tr, tr.k.indexOf(trPr), 1, next);
        trPr = next;
      }
      const at = tr.k.findIndex((k) => isEl(k) && k.n === 'w:tc');
      const end = tr.k.length - [...tr.k].reverse().findIndex((k) => isEl(k) && k.n === 'w:tc');
      this.splice(path, tr, at, end - at, ...tr.k.slice(at, end).filter((k) => isEl(k) && k.n !== 'w:tc'), ...made[0]);
      if (parts === 1) return;
      const ex = kid(tr, 'w:tblPrEx');
      if (trPr) trPr = setProp(trPr, TR_ORDER, 'w:cnfStyle', null);
      const more = made.slice(1).map((cells) => mk('w:tr', {}, [...(ex ? [ex] : []), ...(trPr?.k.length ? [trPr] : []), ...cells]));
      this.splice(path, tbl, tbl.k.indexOf(tr) + 1, 0, ...more);
    });
    const oldGrid = kid(tbl, 'w:tblGrid');
    if (newCols && oldGrid) this.splice(path, tbl, tbl.k.indexOf(oldGrid), 1, mk('w:tblGrid', {}, widths.map((w) => mk('w:gridCol', w ? { 'w:w': w } : {}))));
    return op.from;
  }

  private cellShade(op: Extract<DocxOp, { kind: 'cellShade' }>): void {
    const { table, grid, y0, y1, x0, x1 } = this.cellsFor(op);
    // "No colour" must be written when the style of the table can have one.
    const fill = op.fill ?? (wval(kid(table.el, 'w:tblPr'), 'w:tblStyle') ? 'auto' : null);
    const shd = fill === null ? null : mk('w:shd', { 'w:val': 'clear', 'w:color': 'auto', 'w:fill': fill });
    for (const c of grid.rows.slice(y0, y1 + 1).flat()) {
      if (c.from < x0 || c.from > x1) continue;
      this.setTcPr(table.story.path, c.tc, setProp(kid(c.tc, 'w:tcPr') ?? mk('w:tcPr'), TC_ORDER, 'w:shd', shd));
    }
  }

  /** Every line belongs to the cells on both sides of it: Word shows it when one of them has it. */
  private cellBorders(op: Extract<DocxOp, { kind: 'cellBorders' }>): void {
    const { table, grid, y0, y1, x0, x1 } = this.cellsFor(op);
    const { sides, line } = op;
    const on = (side: DocxSides): boolean => sides === 'all' || sides === side || (sides === 'outside' && side !== 'inside');
    /** The line before row / column `at` of the block. */
    const wanted = (at: number, a: number, b: number, before: DocxSides, after: DocxSides): boolean => at >= a && at <= b + 1 && on(at === a ? before : at === b + 1 ? after : 'inside');
    const made = (name: string): XEl => mk(`w:${name}`, line ? { 'w:val': 'single', 'w:sz': Math.round(line.size * 8), 'w:space': 0, 'w:color': line.color ?? 'auto' } : { 'w:val': 'nil' });
    grid.rows.forEach((row, y) => {
      if (y < y0 - 1 || y > y1 + 1) return;
      for (const c of row) {
        const old = kid(c.tc, 'w:tcPr') ?? mk('w:tcPr');
        let tcPr = old;
        const end = c.from + c.span;
        if (c.from >= x0 && end <= x1 + 1) {
          if (c.merge !== 'more' && wanted(y, y0, y1, 'top', 'bottom')) tcPr = withLine(tcPr, 'top', made('top'));
          const goesOn = grid.rows[y + 1]?.some((d) => d.merge === 'more' && d.from === c.from);
          if (!goesOn && wanted(y + 1, y0, y1, 'top', 'bottom')) tcPr = withLine(tcPr, 'bottom', made('bottom'));
        }
        if (y >= y0 && y <= y1) {
          if (wanted(c.from, x0, x1, 'left', 'right')) tcPr = withLine(tcPr, 'left', made('left'));
          if (wanted(end, x0, x1, 'left', 'right')) tcPr = withLine(tcPr, 'right', made('right'));
        }
        if (tcPr !== old) this.setTcPr(table.story.path, c.tc, tcPr);
      }
    });
  }

  private newCell(like: GridCell, from: number, blank: (from: XEl, tcPr: XEl | undefined) => XEl): { tc: XEl; from: number; span: number; fresh: boolean } {
    const tcPr = kid(like.tc, 'w:tcPr');
    return { tc: blank(like.tc, tcPr && setProp(tcPr, TC_ORDER, 'w:vMerge', null)), from, span: 1, fresh: true };
  }

  private removeTable(table: Ref): DocxPos | undefined {
    this.assertRemovable([table]);
    const box = table.box;
    const at = box.k.indexOf(table.el);
    const near = (list: XNode[]): XEl | undefined => list.find((n): n is XEl => isEl(n) && n.n === 'w:p');
    const next = near(box.k.slice(at + 1)) ?? near(box.k.slice(0, at).reverse());
    if (next) {
      this.splice(table.story.path, box, at, 1);
      return { p: this.idOf(next), o: 0 };
    }
    const p = this.newPara(undefined, undefined, []);
    this.splice(table.story.path, box, at, 1, p);
    return { p: p.id!, o: 0 };
  }

  // ----- edits: pictures, links, breaks -----

  private insertSeg(pos: DocxPos, seg: Seg): void {
    const { ref, info } = this.editable(pos);
    const [left, , right] = this.cut(info.segs, pos.o, pos.o);
    this.setPara(ref, info.pPr, [...left, this.track ? this.ownSeg(seg, left, right) : seg, ...right]);
  }

  /** Stores the picture and returns its relationship id. The same bytes are stored once. */
  private storePicture(story: Story, data: Uint8Array): { id: string; width: number; height: number } {
    const pic = docxPicture(data);
    if (!pic) throw blocked('This picture cannot be used in a Word document. Use a PNG, JPEG, GIF or BMP picture.');
    let path = [...this.bin].find(([, d]) => Buffer.compare(d, data) === 0)?.[0];
    if (!path) {
      let n = 1;
      const taken = (i: number): boolean => new RegExp(`(^|\\n)${this.beside(`media/image${i}`).toLowerCase()}\\.`).test(this.partNames) || [...this.bin.keys()].some((k) => k.startsWith(this.beside(`media/image${i}.`)));
      while (taken(n)) n++;
      path = this.beside(`media/image${n}.${pic.ext}`);
      this.addPart(path, { bin: data });
      this.addType('Default', pic.ext, pic.type);
    }
    const known = this.rels(story.path).find((r) => attr(r, 'TargetMode') !== 'External' && resolveTarget(story.path, attr(r, 'Target') ?? '') === path);
    return { id: known ? attr(known, 'Id')! : this.addRel(story.path, 'image', `/${path}`), width: pic.width, height: pic.height };
  }

  private newDrawingId(): number {
    let id = 0;
    for (const s of this.stories) for (const m of xmlOf(this.box(s)).matchAll(/<wp:docPr\s[^>]*?\bid="(\d+)"/g)) id = Math.max(id, Number(m[1]));
    return id >= 0x7ffffffe ? 1 : id + 1;
  }

  /** Keeps a picture for 'picturePaste' as it is in the file (size, crop, effects). null: it cannot be copied. */
  private pictureCopy(at: DocxPos): number | null {
    const { ref, seg } = this.pictureAt(at);
    const node = seg.n![0] as XEl;
    if (seg.obj!.info === 'old') return null;
    const rels = new Map<string, { type: string; target: string; external: boolean }>();
    for (const [, id] of xmlOf(node).matchAll(PIC_REL_RE)) {
      const rel = this.rels(ref.story.path).find((r) => attr(r, 'Id') === id);
      const type = attr(rel, 'Type') ?? '';
      if (!type.startsWith(`${R_NS}/`)) return null;
      rels.set(id, { type: type.slice(R_NS.length + 1), ...this.relTarget(ref.story.path, id)! });
    }
    this.clip = { no: (this.clip?.no ?? 0) + 1, node, path: ref.story.path, rels };
    return this.clip.no;
  }

  private picturePaste(op: Extract<DocxOp, { kind: 'picturePaste' }>): DocxPos {
    const { clip } = this;
    const { path } = this.editable(op.at).ref.story;
    if (clip?.no !== op.clip || [...clip.rels.values()].some((r) => !r.external && !this.hasPart(r.target))) throw blocked('This picture is not in the document any more. Copy it again.');
    const ids = new Map<string, string>();
    for (const [id, want] of clip.rels) {
      const known = this.rels(path).find((r) => {
        const have = this.relTarget(path, attr(r, 'Id'));
        return have && attr(r, 'Type') === `${R_NS}/${want.type}` && have.target === want.target && have.external === want.external;
      });
      ids.set(id, known ? attr(known, 'Id')! : this.addRel(path, want.type, want.external ? want.target : `/${want.target}`, want.external));
    }
    const no = String(this.newDrawingId());
    const node = mapTree(clip.node, (e) => {
      const o = e.o.replace(PIC_REL_RE, (all, id: string) => all.replace(`"${id}"`, `"${ids.get(id)}"`));
      const next = o === e.o ? e : { ...e, o };
      return e.n === 'wp:docPr' ? withAttrs(next, { id: no }) : next;
    });
    // Another part (a header) can lack the prefixes that the picture uses.
    const names = (p: string): Map<string, string> => new Map(Array.from(rootOf(this.xml.get(p)!).o.matchAll(/\s(xmlns:[\w.-]+)\s*=\s*["']([^"']*)["']/g), (m) => [m[1], m[2]]));
    const [from, to] = [names(clip.path), names(path)];
    const text = xmlOf(node);
    const add = [...from].filter(([name, uri]) => to.get(name) !== uri && attr(node, name) === undefined && text.includes(`${name.slice(6)}:`));
    const drawing = withAttrs(node, Object.fromEntries(add.map(([name, uri]) => [name, unescXml(uri)])));
    try {
      checkXml(`<x${[...to].map(([name, uri]) => ` ${name}="${uri}"`).join('')}>${xmlOf(drawing)}</x>`, 'the picture');
    } catch {
      throw blocked('This picture cannot be pasted here.');
    }
    this.insertSeg(op.at, { w: NO_WRAP, r: { o: '<w:r>' }, n: [drawing], obj: { kind: 'image', free: true, text: '' } });
    return { p: op.at.p, o: op.at.o + 1 };
  }

  private pictureInsert(op: Extract<DocxOp, { kind: 'pictureInsert' }>): DocxPos {
    const { ref } = this.editable(op.at);
    const pic = this.storePicture(ref.story, op.data);
    const size = fitPicture(pic.width * 0.75, pic.height * 0.75, op.width, op.height, this.textWidth());
    const id = this.newDrawingId();
    const [cx, cy] = size.map((v) => Math.max(1, Math.round(v * EMU_PER_PT)));
    const alt = op.alt ? ` descr="${escAttr(op.alt)}"` : '';
    const a = 'http://schemas.openxmlformats.org/drawingml/2006';
    const drawing = fromXml(
      `<w:drawing><wp:inline xmlns:wp="${a}/wordprocessingDrawing" distT="0" distB="0" distL="0" distR="0"><wp:extent cx="${cx}" cy="${cy}"/><wp:effectExtent l="0" t="0" r="0" b="0"/><wp:docPr id="${id}" name="Picture ${id}"${alt}/>` +
        `<wp:cNvGraphicFramePr><a:graphicFrameLocks xmlns:a="${a}/main" noChangeAspect="1"/></wp:cNvGraphicFramePr><a:graphic xmlns:a="${a}/main"><a:graphicData uri="${a}/picture"><pic:pic xmlns:pic="${a}/picture">` +
        `<pic:nvPicPr><pic:cNvPr id="${id}" name="Picture ${id}"${alt}/><pic:cNvPicPr/></pic:nvPicPr><pic:blipFill><a:blip${this.rNs(ref.story.path)['xmlns:r'] ? ` xmlns:r="${R_NS}"` : ''} r:embed="${pic.id}"/><a:stretch><a:fillRect/></a:stretch></pic:blipFill>` +
        `<pic:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="${cx}" cy="${cy}"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></pic:spPr></pic:pic></a:graphicData></a:graphic></wp:inline></w:drawing>`,
    );
    this.insertSeg(op.at, { w: NO_WRAP, r: { o: '<w:r>' }, n: [drawing], obj: { kind: 'image', free: true, text: '' } });
    return { p: op.at.p, o: op.at.o + 1 };
  }

  /** The picture at an offset. */
  private pictureAt(at: DocxPos): { ref: Ref; info: ParaInfo; index: number; seg: Seg } {
    const { ref, info } = this.editable(at);
    let o = 0;
    for (let i = 0; i < info.segs.length; i++) {
      const seg = info.segs[i];
      if (o === at.o && seg.obj?.kind === 'image') return { ref, info, index: i, seg };
      o += segLen(seg);
    }
    throw invalid('There is no picture at this place any more. Nothing was changed.');
  }

  private pictureSet(op: Extract<DocxOp, { kind: 'pictureSet' }>): void {
    const { ref, info, index, seg } = this.pictureAt(op.at);
    if (seg.obj!.info === 'old') throw blocked('This picture has an old format (VML). It can be deleted or replaced by a new picture, but not changed.');
    if (this.track && op.data) throw blocked(NOT_TRACKED);
    const old = this.pictureInfo(ref.story, seg.n![0]);
    let [width, height] = [old.width ?? 100, old.height ?? 100];
    let embed: string | undefined;
    if (op.data) {
      const pic = this.storePicture(ref.story, op.data);
      embed = pic.id;
      height = (width * pic.height) / pic.width; // the new picture in the old width, with its own proportions
    }
    if (op.width !== undefined || op.height !== undefined) [width, height] = fitPicture(width, height, op.width, op.height, Infinity);
    const [cx, cy] = [width, height].map((v) => String(Math.max(1, Math.round(v * EMU_PER_PT))));
    const sized = op.data !== undefined || op.width !== undefined || op.height !== undefined;
    const drawing = mapTree(seg.n![0] as XEl, (e) => {
      if (sized && (e.n === 'wp:extent' || (e.n === 'a:ext' && attr(e, 'cx') !== undefined))) return withAttrs(e, { cx, cy });
      if (op.alt !== undefined && (e.n === 'wp:docPr' || e.n === 'pic:cNvPr')) return withAttrs(e, { descr: op.alt || null });
      if (embed && e.n === 'a:blip') return withAttrs({ ...e, k: e.k.filter((k) => !(isEl(k) && k.n === 'a:extLst')) }, { 'r:embed': embed, 'r:link': null, ...this.rNs(ref.story.path) });
      if (embed && e.n === 'a:srcRect') return mk('a:srcRect');
      return e;
    });
    this.setPara(ref, info.pPr, info.segs.map((s, i) => (i === index ? { ...s, n: [drawing] } : s)));
  }

  private linkWrap(story: Story, url: string): Wrap {
    const attrs: Record<string, string> = url.startsWith('#') ? { 'w:anchor': url.slice(1) } : { ...this.rNs(story.path), 'r:id': this.addRel(story.path, 'hyperlink', url, true) };
    return { el: mk('w:hyperlink', { ...attrs, 'w:history': 1 }), head: [] };
  }

  /** The pieces in this link, or (without one) in no link. */
  private linkSegs(mid: readonly Seg[], link: Wrap | undefined, styleId: string | undefined): Seg[] {
    const wrap = link ? [link] : [];
    const runs = new Map<Run, Run>();
    return mid.map((s): Seg => {
      if (link && holdsLink(s)) return s;
      const inner = s.inner?.map((x) => ({ ...x, w: [...wrap, ...x.w.filter((w) => !isLink(w))] }));
      const w = [...wrap, ...s.w.filter((x) => !isLink(x))];
      if (!s.r || s.t === undefined) return { ...s, w, ...(inner ? { inner } : {}) };
      let r = runs.get(s.r);
      if (!r) {
        const was = this.styles.byId.get(wval(s.r.pr, 'w:rStyle') ?? '')?.name ?? '';
        let pr = s.r.pr;
        if (styleId !== undefined) pr = setProp(pr ?? mk('w:rPr'), R_ORDER, 'w:rStyle', mk('w:rStyle', { 'w:val': styleId }));
        else if (pr && /^(followed)?hyperlink$/i.test(was)) pr = setProp(pr, R_ORDER, 'w:rStyle', null);
        runs.set(s.r, (r = { o: s.r.o, pr: pr?.k.length ? pr : undefined, fresh: true }));
      }
      return { ...s, w, r };
    });
  }

  private link(op: Extract<DocxOp, { kind: 'link' }>): DocxPos | undefined {
    if (op.heading !== undefined) op = { ...op, url: `#${this.headingMark(op.heading)}`, heading: undefined };
    let { from, to } = op;
    if (from.p === to.p && from.o === to.o) {
      // The whole link around the caret.
      const { info } = this.editable(from);
      let o = 0;
      let hit: Wrap | undefined;
      for (const s of info.segs) {
        const w = s.w.find(isLink);
        if (w && segLen(s) && o <= from.o && from.o <= o + segLen(s)) hit = w;
        o += segLen(s);
      }
      if (hit) {
        o = 0;
        let [a, b] = [-1, 0];
        for (const s of info.segs) {
          if (s.w.includes(hit) && segLen(s)) {
            if (a < 0) a = o;
            b = o + segLen(s);
          }
          o += segLen(s);
        }
        [from, to] = [{ p: from.p, o: a }, { p: from.p, o: b }];
      } else if (op.url === null) return undefined;
    }
    let { info } = this.editable(from);
    let text = op.text;
    if (this.track && (from.p !== to.p || from.o !== to.o)) {
      // Existing text becomes a link as Word tracks it: the old text deleted, the same text with the link inserted.
      const mid = from.p === to.p ? this.cut(info.segs, from.o, to.o)[1].filter(segLen) : [];
      const own = mid.length > 0 && mid.every((s) => this.isOwn(s));
      if (!own) {
        if (!mid.length || mid.some((s) => s.t === undefined || s.w.some(isLink))) throw blocked(NOT_TRACKED);
        text ??= segsText(mid);
        this.replaceText(from, to, text);
        this.reindex();
        to = { p: from.p, o: from.o + text.length };
        info = this.editable(from).info;
      }
    }
    if (text !== undefined && from.p === to.p && segsText(this.cut(info.segs, from.o, to.o)[1]) !== text) {
      if (!text) throw invalid();
      this.replaceText(from, to, text);
      this.reindex();
      to = { p: from.p, o: from.o + text.length };
    } else if (from.p === to.p && from.o === to.o) {
      this.replaceText(from, to, op.url!);
      this.reindex();
      to = { p: from.p, o: from.o + op.url!.length };
    }
    const known = this.styles.byName('Hyperlink', 'character');
    const styleId = op.url === null ? undefined : this.ensureStyle('Hyperlink', 'character');
    if (styleId !== undefined && !known) this.reindex();
    let link: Wrap | undefined;
    for (const { ref, info: at, a, b } of this.inRange(from, to)) {
      const [left, mid, right] = this.cut(at.segs, a, b);
      if (!mid.some(segLen)) continue;
      if (op.url !== null && mid.every((s) => !segLen(s) || holdsLink(s))) throw blocked('This piece holds a link already, and FileStudio keeps it as it is.');
      // (one relation for all, but an element of its own in each paragraph)
      if (op.url !== null) link = link ? { ...link, el: { ...link.el } } : this.linkWrap(ref.story, op.url);
      this.setPara(ref, at.pPr, [...left, ...this.linkSegs(mid, link, styleId), ...right]);
    }
    return to;
  }

  // ----- edits: bookmarks -----

  /** All names, also the hidden ones, in small letters: for Word "Price" and "price" are the same. */
  private bookmarkNames(): Set<string> {
    const roots = [...this.stories.map((s) => this.box(s)), this.noteRoot('footnote'), this.noteRoot('endnote')];
    return new Set(roots.flatMap((el) => (el ? bookmarksIn(el) : [])).map((name) => name.toLowerCase()));
  }

  private bookmarkPlace(name: string): DocxPos | null {
    const find = (same: (name: string) => boolean): DocxPos | undefined => {
      for (const ref of this.paras) {
        const hit = ref.marks?.some(same) ? { o: 0 } : this.info(ref.el).bookmarks.find((b) => same(b.name));
        if (hit) return { p: ref.el.id!, o: hit.o };
      }
      return undefined;
    };
    return find((n) => n === name) ?? find((n) => n.toLowerCase() === name.toLowerCase()) ?? null;
  }

  private bookmarkAdd(op: Extract<DocxOp, { kind: 'bookmarkAdd' }>): DocxPos {
    const [a, b] = [this.editable(op.from), this.editable(op.to)];
    if (a.ref.story !== b.ref.story || b.ref.at < a.ref.at || (a.ref === b.ref && op.to.o < op.from.o)) throw invalid();
    if (this.bookmarkNames().has(op.name.toLowerCase())) throw blocked(`This document has a bookmark with the name “${op.name}” already. Use another name.`);
    const id = this.newId();
    const start = (l: Seg[], r: Seg[]): Seg => ({ w: sharedWraps(l, r), n: [mk('w:bookmarkStart', { 'w:id': id, 'w:name': op.name })] });
    const end = (l: Seg[], r: Seg[]): Seg => ({ w: sharedWraps(l, r), n: [mk('w:bookmarkEnd', { 'w:id': id })] });
    if (a.ref === b.ref) {
      const [left, mid, right] = this.cut(a.info.segs, op.from.o, op.to.o);
      this.setPara(a.ref, a.info.pPr, [...left, start(left, [...mid, ...right]), ...mid, end([...left, ...mid], right), ...right]);
      return op.to;
    }
    const [left, mid, rest] = this.cut(a.info.segs, op.from.o, a.info.len);
    this.setPara(a.ref, a.info.pPr, [...left, start(left, [...mid, ...rest]), ...mid, ...rest]);
    const [before, inside, right] = this.cut(b.info.segs, 0, op.to.o);
    this.setPara(b.ref, b.info.pPr, [...before, ...inside, end([...before, ...inside], right), ...right]);
    return op.to;
  }

  /** Both marks go; the text stays. */
  private bookmarkDelete(name: string): void {
    let id: string | undefined;
    let done = false;
    const isIt = (e: XEl): boolean => {
      if (done || (id === undefined ? e.n !== 'w:bookmarkStart' || attr(e, 'w:name') !== name : e.n !== 'w:bookmarkEnd' || attr(e, 'w:id') !== id)) return false;
      if (id === undefined) id = attr(e, 'w:id') ?? '';
      else done = true;
      return true;
    };
    const locked = 'This bookmark starts or ends in a protected part of the document. Delete it in Word.';
    const without = (el: XEl, lock: boolean): XEl => {
      const k = el.k.flatMap((node): XNode[] => {
        if (!isEl(node)) return [node];
        if (!isIt(node)) return [without(node, lock || node.n === 'w:sdt' || node.n === 'mc:AlternateContent')];
        if (lock) throw blocked(locked);
        return [];
      });
      return k.length === el.k.length && k.every((x, i) => x === el.k[i]) ? el : withKids(el, k);
    };
    this.eachBlock((node, lock) => without(withKids(mk('x'), [node]), lock || Boolean(this.refs.get(node.id ?? 0)?.lock)).k, /^w:bookmark(Start|End)$/);
    if (id === undefined) throw invalid('This bookmark is not in the document any more. Nothing was changed.');
  }

  /** The hidden bookmark of a heading for a link to it, as Word makes it for a cross-reference. (A name like _Toc1 can go with the next table of contents of Word.) */
  private headingMark(p: number): string {
    const { ref, info } = this.editable({ p, o: 0 });
    const have = info.bookmarks.find((b) => !b.o && /^_Ref\d+$/.test(b.name));
    if (have) return have.name;
    const names = this.bookmarkNames();
    let no = 200_000_001;
    while (names.has(`_ref${no}`)) no++;
    const id = this.newId();
    this.replaceBlock(ref, [withKids(ref.el, [...(info.pPr ? [info.pPr] : []), mk('w:bookmarkStart', { 'w:id': id, 'w:name': `_Ref${no}` }), ...ref.el.k.filter((k) => k !== info.pPr), mk('w:bookmarkEnd', { 'w:id': id })])]);
    return `_Ref${no}`;
  }

  // ----- edits: page setup -----

  /** The sections; `ref`: the paragraph that holds the properties. The last one can be missing in the file. */
  private pageSections(): { el?: XEl; ref?: Ref }[] {
    const body = this.box(this.stories[0]);
    const holders = new Map(this.tops[0].flatMap((ref): [XEl, Ref][] => (ref.kind === 'p' && this.info(ref.el).sect ? [[kid(this.info(ref.el).pPr, 'w:sectPr')!, ref]] : [])));
    const out: { el?: XEl; ref?: Ref }[] = this.sections().map((el) => ({ el, ref: holders.get(el) }));
    if (!body.k.some((k) => isEl(k) && k.n === 'w:sectPr')) out.push({});
    return out;
  }

  /** Which section a place belongs to. A header: the first section that shows it. */
  private sectionOf(at: DocxPos, list: ReturnType<DocxEngine['pageSections']>): number {
    const { ref } = this.para(at);
    const i = list.findIndex(({ el, ref: end }) => (ref.story.kind === 'body' ? !end || end.at >= ref.at : kids(el).some((r) => /^w:(header|footer)Reference$/.test(r.n) && this.relTarget(this.main, attr(r, 'r:id'))?.target === ref.story.path)));
    return i < 0 ? list.length - 1 : i;
  }

  /** The measures of a section in twentieths of a point; refused when they cannot be read. */
  private pageOf({ el, ref }: { el?: XEl; ref?: Ref }): Record<'width' | 'height' | 'top' | 'right' | 'bottom' | 'left' | 'gutter', number> {
    const refuse = (why: string): EngineRefusal => blocked(`The page settings cannot be changed here: ${why}. Change them in Word.`);
    if (el && (ref ? ref.lock : !this.box(this.stories[0]).k.includes(el))) throw refuse('a section of this document ends in a content control or another protected part');
    if (kid(el, 'w:sectPrChange')) throw refuse('they hold a tracked change');
    if (kids(el, 'w:pgSz').length > 1 || kids(el, 'w:pgMar').length > 1) throw refuse('a section of this document has them twice');
    const [size, margins] = [kid(el, 'w:pgSz'), kid(el, 'w:pgMar')];
    const num = (from: XEl | undefined, name: string, other: number): number => {
      const text = attr(from, `w:${name}`);
      if (text === undefined) return other;
      if (!/^-?\d{1,6}(\.\d+)?$/.test(text.trim())) throw refuse('a section of this document has measures in an unusual form');
      return Math.round(Number(text));
    };
    return { width: num(size, 'w', 12240), height: num(size, 'h', 15840), top: num(margins, 'top', 1440), right: num(margins, 'right', 1440), bottom: num(margins, 'bottom', 1440), left: num(margins, 'left', 1440), gutter: num(margins, 'gutter', 0) };
  }

  private page(at: DocxPos): DocxPage {
    if (this.track) return { reason: NOT_TRACKED };
    const list = this.pageSections();
    const i = this.sectionOf(at, list);
    try {
      const { gutter: _, ...page } = this.pageOf(list[i]);
      return { ...(Object.fromEntries(Object.entries(page).map(([k, v]) => [k, v / 20])) as typeof page), section: i + 1, sections: list.length };
    } catch (err) {
      if (err instanceof EngineRefusal) return { reason: err.message };
      throw err;
    }
  }

  private pageSetup(op: Extract<DocxOp, { kind: 'pageSetup' }>): void {
    const list = this.pageSections();
    const which = this.sectionOf(op.at, list);
    list.forEach((section, i) => {
      if (!op.all && i !== which) return;
      const next = this.newPage(section, op.set, list.length > 1 ? ` in section ${i + 1}` : '');
      if (!next) return;
      if (section.ref) return this.setBlockProps(section.ref, this.pProp(this.info(section.ref.el).pPr, 'w:sectPr', next));
      const body = this.box(this.stories[0]);
      this.splice(this.main, body, section.el ? body.k.indexOf(section.el) : body.k.length, section.el ? 1 : 0, next);
    });
  }

  /** The section properties with the values that change; undefined = nothing changes. */
  private newPage(section: { el?: XEl; ref?: Ref }, set: DocxPageSet, where: string): XEl | undefined {
    const old = this.pageOf(section);
    const now = { ...old };
    const wide = old.width > old.height;
    const landscape = set.landscape ?? wide;
    const sides = (set.size ? set.size.map((v) => Math.round(v * 20)) : [old.width, old.height]).sort((a, b) => a - b);
    [now.width, now.height] = landscape ? [sides[1], sides[0]] : sides;
    for (const side of ['top', 'right', 'bottom', 'left'] as const) if (set[side] !== undefined) now[side] = Math.round(set[side] * 20);
    const sized = now.width !== old.width || now.height !== old.height;
    const moved = (['top', 'right', 'bottom', 'left'] as const).filter((side) => now[side] !== old[side]);
    if (!sized && !moved.length) return undefined;
    const room = now.width - now.left - now.right - now.gutter;
    if (room < 567 || now.height - Math.abs(now.top) - Math.abs(now.bottom) < 567) throw blocked(`These margins leave no room for the text${where}. Use smaller margins or larger paper.`);
    let out = section.el ?? mk('w:sectPr');
    const cols = kid(out, 'w:cols');
    if (kids(cols, 'w:col').length && onOff(cols && withAttrs(cols, { 'w:val': attr(cols, 'w:equalWidth') ?? '1' })) === false && room !== old.width - old.left - old.right - old.gutter) {
      throw blocked(`The text${where} stands in columns with their own widths, and they would not fit the new page. Change the page in Word.`);
    }
    if (sized) {
      const other = Math.min(old.width, old.height) !== sides[0] || Math.max(old.width, old.height) !== sides[1];
      // (w:code is the number of the old paper for the printer)
      out = setProp(out, SECT_ORDER, 'w:pgSz', withAttrs(kid(out, 'w:pgSz') ?? mk('w:pgSz'), { 'w:w': String(now.width), 'w:h': String(now.height), ...(landscape !== wide ? { 'w:orient': landscape ? 'landscape' : null } : {}), ...(other ? { 'w:code': null } : {}) }));
    }
    if (moved.length) {
      const margins = kid(out, 'w:pgMar') ?? mk('w:pgMar', { 'w:top': old.top, 'w:right': old.right, 'w:bottom': old.bottom, 'w:left': old.left, 'w:header': 720, 'w:footer': 720, 'w:gutter': 0 });
      out = setProp(out, SECT_ORDER, 'w:pgMar', withAttrs(margins, Object.fromEntries(moved.map((side) => [`w:${side}`, String(now[side])]))));
    }
    return out;
  }

  private pageBreak(at: DocxPos): DocxPos | undefined {
    const { ref } = this.editable(at);
    if (ref.up || ref.story.kind !== 'body') throw blocked('A page break is only possible in the text of the document, not in a table, header or footer.');
    this.insertSeg(at, { w: NO_WRAP, r: { o: '<w:r>' }, n: [mk('w:br', { 'w:type': 'page' })], obj: { kind: 'pageBreak', free: true, text: '' } });
    this.reindex();
    return this.replaceText({ p: at.p, o: at.o + 1 }, { p: at.p, o: at.o + 1 }, '\n');
  }

  /** A paragraph with a bottom border, as Word makes it from "---". */
  private line(at: DocxPos): DocxPos {
    const { ref, info } = this.editable(at);
    const pPr = mk('w:pPr', {}, [mk('w:pBdr', {}, [mk('w:bottom', { 'w:val': 'single', 'w:sz': 6, 'w:space': 1, 'w:color': 'auto' })])]);
    const rule = this.newPara(undefined, this.track ? this.freshProps(pPr) : pPr, []);
    if (!info.len && info.numId === undefined) {
      this.splice(ref.story.path, ref.box, ref.box.k.indexOf(ref.el), 0, rule);
      return { p: at.p, o: 0 };
    }
    this.insertBlock(ref, info, rule);
    const next = ref.box.k.slice(ref.box.k.indexOf(rule) + 1).find((n): n is XEl => isEl(n) && n.n === 'w:p');
    return { p: next ? this.idOf(next) : rule.id!, o: 0 };
  }

  private headerAdd(which: 'header' | 'footer'): DocxPos {
    if (!this.extras().canAdd.includes(which)) throw blocked(`This document has a ${which} already.`);
    let n = 1;
    while (this.hasPart(this.beside(`${which}${n}.xml`))) n++;
    const path = this.beside(`${which}${n}.xml`);
    const tag = which === 'header' ? 'w:hdr' : 'w:ftr';
    const style = this.styles.byName(which);
    this.addPart(path, { xml: `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\r\n<${tag} xmlns:w="${W_NS}" xmlns:r="${R_NS}"><w:p>${style ? `<w:pPr><w:pStyle w:val="${escAttr(style.id)}"/></w:pPr>` : ''}</w:p></${tag}>` });
    const id = this.addRel(this.main, which, `${which}${n}.xml`);
    this.addType('Override', `/${path}`, `application/vnd.openxmlformats-officedocument.wordprocessingml.${which}+xml`);
    const ref = mk(`w:${which}Reference`, { ...this.rNs(this.main), 'w:type': 'default', 'r:id': id });
    const add = (sect: XEl): XEl => {
      const at = sect.k.reduce<number>((n, k, i) => (isEl(k) && /^w:(header|footer)Reference$/.test(k.n) ? i + 1 : n), 0);
      return withKids(sect, [...sect.k.slice(0, at), ref, ...sect.k.slice(at)]);
    };
    const first = this.sections()[0];
    const body = first && this.tops[0].find((r) => r.kind === 'p' && kid(this.info(r.el).pPr, 'w:sectPr') === first);
    if (body) {
      const info = this.info(body.el);
      this.setPara(body, this.pProp(info.pPr, 'w:sectPr', add(first)), info.segs);
    } else {
      const box = this.box(this.stories[0]);
      const at = first ? box.k.indexOf(first) : box.k.length;
      if (at < 0) throw blocked('The page settings of this document are inside a content control, so a header or footer cannot be added here.');
      this.splice(this.main, box, at, first ? 1 : 0, first ? add(first) : mk('w:sectPr', {}, [ref]));
    }
    const p = kid(rootOf(this.xml.get(path)!), 'w:p')!;
    return { p: this.idOf(p), o: 0 };
  }

  // ----- edits: comments -----

  private assertComments(): void {
    if (this.commentLock) throw blocked(this.commentLock);
  }

  private commentAt(id: string): XEl {
    this.assertComments();
    const hit = kids(this.commentRoot('comments'), 'w:comment').find((c) => attr(c, 'w:id') === id);
    if (!hit) throw invalid('This comment is not in the document any more. Nothing was changed.');
    return hit;
  }

  private commentAdd(op: Extract<DocxOp, { kind: 'commentAdd' }>): void {
    this.assertComments();
    const [a, b] = [this.editable(op.from), this.editable(op.to)];
    if (a.ref.story.kind !== 'body') throw blocked('Word has no comments in headers and footers. Select text of the document.');
    if (a.ref.story !== b.ref.story || b.ref.at < a.ref.at || (a.ref === b.ref && op.to.o < op.from.o)) throw invalid();
    const id = attr(this.commentNew(op.author, op.text), 'w:id')!;
    const start = (l: Seg[], r: Seg[]): Seg => ({ w: sharedWraps(l, r), n: [mk('w:commentRangeStart', { 'w:id': id })] });
    const end = (l: Seg[], r: Seg[]): Seg[] => {
      const w = sharedWraps(l, r);
      const ref = this.commentRef(id);
      return [{ w, n: [mk('w:commentRangeEnd', { 'w:id': id })] }, { w, r: { o: '<w:r>', pr: kid(ref, 'w:rPr') }, n: [kid(ref, 'w:commentReference')!] }];
    };
    if (a.ref === b.ref) {
      const [left, mid, right] = this.cut(a.info.segs, op.from.o, op.to.o);
      this.setPara(a.ref, a.info.pPr, [...left, start(left, [...mid, ...right]), ...mid, ...end([...left, ...mid], right), ...right]);
      return;
    }
    const [left, mid, rest] = this.cut(a.info.segs, op.from.o, a.info.len);
    this.setPara(a.ref, a.info.pPr, [...left, start(left, [...mid, ...rest]), ...mid, ...rest]);
    const [before, inside, right] = this.cut(b.info.segs, 0, op.to.o);
    this.setPara(b.ref, b.info.pPr, [...before, ...inside, ...end([...before, ...inside], right), ...right]);
  }

  /** The run that shows where a comment is. */
  private commentRef(id: string): XEl {
    const style = this.styles.byName('annotation reference', 'character');
    return mk('w:r', {}, [...(style ? [mk('w:rPr', {}, [mk('w:rStyle', { 'w:val': style.id })])] : []), mk('w:commentReference', { 'w:id': id })]);
  }

  /** Stores a new comment without a place in the text. */
  private commentNew(author: string, text: string): XEl {
    let path = this.commentPart('comments');
    if (!path || !this.xml.has(path)) {
      const known = path;
      for (let n = 0; !path || this.hasPart(path); n++) path = this.beside(`comments${n || ''}.xml`);
      this.addPart(path, { xml: `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\r\n<w:comments xmlns:w="${W_NS}"></w:comments>` });
      if (path !== known) this.addRel(this.main, 'comments', path.slice(path.lastIndexOf('/') + 1));
      this.addType('Override', `/${path}`, 'application/vnd.openxmlformats-officedocument.wordprocessingml.comments+xml');
    }
    // An id that no comment and no left-over mark has.
    let id = 0;
    for (const m of (xmlOf(this.box(this.stories[0])) + xmlOf(rootOf(this.xml.get(path)!))).matchAll(/<w:comment(?:RangeStart|RangeEnd|Reference)?\s[^>]*?w:id="(\d{1,9})"/g)) id = Math.max(id, Number(m[1]) + 1);
    const initials = author.split(/\s+/).map((w) => Array.from(w)[0] ?? '').slice(0, 4).join('').toUpperCase();
    const date = wordNow();
    this.addToRoot(path, mk('w:comment', { 'w:id': id, 'w:author': author, 'w:date': date, 'w:initials': initials }, text.split('\n').map((line, i) => this.commentPara(line, i === 0))));
    return this.commentAt(String(id));
  }

  /** The comment that starts the thread. */
  private threadOf(id: string): XEl {
    const up = this.commentText.find((c) => c.id === id)?.replyTo;
    return this.commentAt(up ?? id);
  }

  /** The entry of a comment in commentsExtended: which comment it answers, and if it is resolved. Without one it gets one. */
  private commentEx(id: string, parent?: string): XEl {
    const comments = this.commentPart('comments')!;
    let paraId = paraIdOf(this.commentAt(id));
    if (!paraId) {
      const comment = this.commentAt(id);
      const p = kids(comment, 'w:p').pop();
      if (!p) throw blocked('This comment has an unusual form, so it cannot be answered here. Use Word.');
      const used = new Set(this.commentText.map((c) => paraIdOf(this.commentAt(c.id))));
      const taken = (x: string): boolean => used.has(x) || this.stories.some((s) => xmlOf(this.box(s)).includes(`"${x}"`));
      do paraId = randomInt(1, 0x7fffffff).toString(16).toUpperCase().padStart(8, '0');
      while (taken(paraId));
      const ns: Record<string, string> = attr(rootOf(this.xml.get(comments)!), 'xmlns:w14') ? {} : { 'xmlns:w14': W14_NS };
      this.splice(comments, comment, comment.k.indexOf(p), 1, withAttrs(p, { ...ns, 'w14:paraId': paraId }));
    }
    let path = this.commentPart('commentsExtended');
    if (!path || !this.xml.has(path)) {
      const known = path;
      for (let n = 0; !path || this.hasPart(path); n++) path = this.beside(`commentsExtended${n || ''}.xml`);
      this.addPart(path, { xml: `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\r\n<w15:commentsEx xmlns:w15="${W15_NS}"></w15:commentsEx>` });
      if (path !== known) this.addRel(this.main, 'http://schemas.microsoft.com/office/2011/relationships/commentsExtended', path.slice(path.lastIndexOf('/') + 1));
      this.addType('Override', `/${path}`, 'application/vnd.openxmlformats-officedocument.wordprocessingml.commentsExtended+xml');
    }
    const find = (): XEl | undefined => kids(this.commentRoot('commentsExtended')).find((e) => localAttr(e, 'paraId') === paraId);
    if (!find()) {
      const ns = this.commentRoot('commentsExtended')!.n.replace(/:?commentsEx$/, '');
      if (!ns) throw blocked('The answers of the comments in this document use unusual names, so they cannot be changed here.');
      this.addToRoot(path, mk(`${ns}:commentEx`, { [`${ns}:paraId`]: paraId, ...(parent === undefined ? {} : { [`${ns}:paraIdParent`]: parent }), [`${ns}:done`]: 0 }));
    }
    return find()!;
  }

  private assertInText(id: string): void {
    if (this.noteComments.has(id)) throw blocked('This comment is in a footnote or endnote. Answer it in Word.');
  }

  private commentReply(op: Extract<DocxOp, { kind: 'commentReply' }>): void {
    this.assertComments();
    const top = attr(this.threadOf(op.id), 'w:id')!;
    this.assertInText(top);
    // The answer has the place of the thread: behind the marks of its last comment.
    const marks = (n: string): Set<string> => new Set(Array.from(xmlOf(this.box(this.stories[0])).matchAll(new RegExp(`<w:comment${n}\\s[^>]*?w:id="(\\d+)"`, 'g')), (m) => m[1]));
    const [starts, ends, refs] = [marks('RangeStart'), marks('RangeEnd'), marks('Reference')];
    const last = [top, ...this.commentText.filter((c) => c.replyTo === top).map((c) => c.id)].filter((x) => refs.has(x)).pop();
    if (last === undefined) throw blocked('The text of this comment is not in the document any more, so it cannot be answered.');
    const id = attr(this.commentNew(op.author, op.text), 'w:id')!;
    this.commentEx(id, localAttr(this.commentEx(top), 'paraId'));
    const ranged = starts.has(last) && ends.has(last);
    const add = (el: XEl): XEl => {
      let changed = false;
      const k = el.k.flatMap((node): XNode[] => {
        if (!isEl(node)) return [node];
        const mine = attr(node, 'w:id') === last;
        if (ranged && mine && node.n === 'w:commentRangeStart') {
          changed = true;
          return [node, mk('w:commentRangeStart', { 'w:id': id })];
        }
        if (node.n === 'w:r' && kids(node, 'w:commentReference').some((x) => attr(x, 'w:id') === last)) {
          changed = true;
          return [node, ...(ranged ? [mk('w:commentRangeEnd', { 'w:id': id })] : []), this.commentRef(id)];
        }
        const next = add(node);
        changed ||= next !== node;
        return [next];
      });
      return changed ? { ...el, k } : el;
    };
    this.eachBlock((node) => add(withKids(mk('x'), [node])).k);
  }

  private commentDone(op: Extract<DocxOp, { kind: 'commentDone' }>): void {
    this.assertComments();
    const top = attr(this.threadOf(op.id), 'w:id')!;
    for (const id of [top, ...this.commentText.filter((c) => c.replyTo === top).map((c) => c.id)]) {
      const ex = this.commentEx(id);
      const root = this.commentRoot('commentsExtended')!;
      const name = `${ex.n.split(':')[0]}:done`;
      if ((attr(ex, name) === '1') !== op.done) this.splice(this.commentPart('commentsExtended')!, root, root.k.indexOf(ex), 1, withAttrs(ex, { [name]: op.done ? '1' : '0' }));
    }
  }

  private commentPara(text: string, first: boolean): XEl {
    const style = this.styles.byName('annotation text');
    const mark = this.styles.byName('annotation reference', 'character');
    return this.newPara(undefined, style && mk('w:pPr', {}, [mk('w:pStyle', { 'w:val': style.id })]), [
      ...(first ? [{ w: NO_WRAP, r: { o: '<w:r>', ...(mark ? { pr: mk('w:rPr', {}, [mk('w:rStyle', { 'w:val': mark.id })]) } : {}) }, n: [mk('w:annotationRef')] }] : []),
      ...(text ? [{ w: NO_WRAP, r: { o: '<w:r>' }, t: text }] : []),
    ]);
  }

  private commentSet(op: Extract<DocxOp, { kind: 'commentSet' }>): void {
    const comment = this.commentAt(op.id);
    const old = paraLines(comment);
    if (!old) throw blocked('This comment holds more than text (for example a picture). Change it in Word.');
    if (op.text === old.join('\n').replace(/\v/g, '\n')) return;
    this.setLines(this.commentPart('comments')!, comment, old, op.text.split('\n'), 'w:annotationRef', (text) => this.commentPara(text, false));
  }

  /** Only the lines that differ change, and in them only the letters that differ: the rest keeps its format. `mark`: stands in the first line. */
  private setLines(path: string, comment: XEl, old: readonly string[], lines: readonly string[], mark: string, newLine: (text: string) => XEl): void {
    const ps = kids(comment, 'w:p');
    let head = 0;
    while (head < Math.min(old.length, lines.length) - 1 && old[head] === lines[head]) head++;
    let tail = 0;
    while (tail < Math.min(old.length, lines.length) - 1 - head && old[old.length - 1 - tail] === lines[lines.length - 1 - tail]) tail++;
    const [was, now] = [ps.slice(head, ps.length - tail), lines.slice(head, lines.length - tail)];
    // The last paragraph keeps its id: the answers point to it. New lines come before it.
    const next = now.map((text, i) => {
      const p = i === now.length - 1 ? was[was.length - 1] : i < was.length - 1 ? was[i] : undefined;
      return p ? this.retext(p, text) : newLine(text);
    });
    const isRef = (k: XNode): boolean => isEl(k) && k.n === 'w:r' && Boolean(kid(k, mark)) && kids(k).every((x) => x.n === 'w:rPr' || x.n === mark);
    const ref = head ? undefined : was[0].k.find(isRef);
    if (ref && !next[0].k.some(isRef)) {
      const at = next[0].k.findIndex((k) => isEl(k) && k.n === 'w:pPr') + 1;
      next.forEach((p, i) => (next[i] = withKids(p, i ? p.k.filter((k) => !isRef(k)) : [...p.k.slice(0, at), ref, ...p.k.slice(at)])));
    }
    const at = comment.k.indexOf(was[0]);
    this.splice(path, comment, at, comment.k.indexOf(was[was.length - 1]) - at + 1, ...next);
  }

  /** A copy of a paragraph with another text. */
  private retext(p: XEl, text: string): XEl {
    const segs = readSegs(p);
    const old = segsText(segs);
    let a = 0;
    while (a < Math.min(old.length, text.length) && old[a] === text[a]) a++;
    if (/[\ud800-\udbff]/.test(old[a - 1] ?? '')) a--;
    let b = 0;
    while (b < Math.min(old.length, text.length) - a && old[old.length - 1 - b] === text[text.length - 1 - b]) b++;
    if (/[\udc00-\udfff]/.test(old[old.length - b] ?? '')) b--;
    const [left, gone, right] = this.cut(segs, a, old.length - b);
    const added = text.slice(a, text.length - b);
    const like = [...gone, ...[...left].reverse(), ...right].find((s) => s.t !== undefined && s.r);
    const pPr = kid(p, 'w:pPr');
    return withKids(p, [...(pPr ? [pPr] : []), ...writeSegs([...left, ...(added ? [{ w: sharedWraps(left, right), r: like?.r ?? { o: '<w:r>' }, t: added }] : []), ...this.drop(gone), ...right])]);
  }

  private commentDelete(id: string): void {
    this.commentAt(id);
    // The answers go with it.
    const ids = new Set([id]);
    for (let size = 0; size !== ids.size; ) {
      size = ids.size;
      for (const c of this.commentText) if (c.replyTo !== undefined && ids.has(c.replyTo)) ids.add(c.id);
    }
    if ([...ids].some((x) => this.noteComments.has(x))) throw blocked('This comment is in a footnote or endnote. Delete it in Word.');
    const root = this.commentRoot('comments')!;
    const paraIds = new Set<string>();
    for (const c of kids(root, 'w:comment')) {
      if (!ids.has(attr(c, 'w:id') ?? '')) continue;
      for (const p of kids(c, 'w:p')) if (localAttr(p, 'paraId')) paraIds.add(localAttr(p, 'paraId')!);
      this.splice(this.commentPart('comments')!, root, root.k.indexOf(c), 1);
    }
    const durable = new Set<string>();
    for (const [name, key, dead] of [['commentsExtended', 'paraId', paraIds], ['commentsIds', 'paraId', paraIds], ['commentsExtensible', 'durableId', durable]] as const) {
      const list = this.commentRoot(name);
      for (const e of kids(list)) {
        if (!dead.has(localAttr(e, key) ?? '')) continue;
        if (name === 'commentsIds' && localAttr(e, 'durableId')) durable.add(localAttr(e, 'durableId')!);
        this.splice(this.commentPart(name)!, list!, list!.k.indexOf(e), 1);
      }
    }
    this.eachBlock((node) => withoutComments(withKids(mk('x'), [node]), ids).k);
  }

  /** Changes the marks of comments (or other marks): `change` gets every paragraph and every mark between blocks. */
  private eachBlock(change: (node: XEl, lock: boolean) => XNode[], marks = COMMENT_MARK_RE): void {
    const walk = (path: string, box: XEl, lock: boolean): void => {
      for (const node of [...box.k]) {
        if (!isEl(node)) continue;
        if (node.n !== 'w:p' && !marks.test(node.n)) {
          walk(path, node, lock || node.n === 'w:sdt');
          continue;
        }
        const next = change(node, lock);
        if (next[0] !== node || next.length > 1) this.splice(path, box, box.k.indexOf(node), 1, ...next);
      }
    };
    for (const story of this.stories) walk(story.path, this.box(story), false);
  }

  // ----- edits: footnotes and endnotes -----

  /** A run that shows the number of a note, in the text or in the note itself. */
  private noteRun(kind: NoteKind, inner: XEl): XEl {
    return mk('w:r', {}, [mk('w:rPr', {}, [mk('w:rStyle', { 'w:val': this.ensureStyle(`${kind} reference`, 'character') })]), inner]);
  }

  private notePara(kind: NoteKind, text: string, first: boolean): XEl {
    const style = this.ensureStyle(`${kind} text`);
    return this.newPara(undefined, mk('w:pPr', {}, [mk('w:pStyle', { 'w:val': style })]), [
      ...(first ? [{ w: NO_WRAP, n: [this.noteRun(kind, mk(`w:${kind}Ref`))] }] : []),
      ...(text ? [{ w: NO_WRAP, r: { o: '<w:r>' }, t: text }] : []),
    ]);
  }

  private noteAt(id: string): { kind: NoteKind; path: string; el: XEl } {
    const [kind, no] = id.split(':') as [NoteKind, string];
    const known = this.noteNo.has(id);
    if (!known) throw invalid('This note is not in the document any more. Nothing was changed.');
    const el = kids(this.noteRoot(kind), `w:${kind}`).find((n) => attr(n, 'w:id') === no);
    if (!el) throw blocked('The notes of this document have an unusual form, so they cannot be changed here.');
    return { kind, path: this.notePart(kind)!, el };
  }

  private noteAdd(op: Extract<DocxOp, { kind: 'noteAdd' }>): DocxPos {
    const { ref, info } = this.editable(op.at);
    const kind = op.note;
    if (ref.story.kind !== 'body') throw blocked('Word has no notes in headers and footers. Put the cursor into the text of the document.');
    let path = this.notePart(kind);
    if (!path || !this.xml.has(path)) {
      if (path && this.hasPart(path)) throw blocked('The notes of this document have an unusual form, so they cannot be changed here.');
      const known = path;
      for (let n = 0; !path || this.hasPart(path); n++) path = this.beside(`${kind}s${n || ''}.xml`);
      const line = (type: string, id: number): string => `<w:${kind} w:type="${type}" w:id="${id}"><w:p><w:pPr><w:spacing w:after="0" w:line="240" w:lineRule="auto"/></w:pPr><w:r><w:${type}/></w:r></w:p></w:${kind}>`;
      this.addPart(path, { xml: `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\r\n<w:${kind}s xmlns:w="${W_NS}">${line('separator', -1)}${line('continuationSeparator', 0)}</w:${kind}s>` });
      if (path !== known) this.addRel(this.main, `${kind}s`, path.slice(path.lastIndexOf('/') + 1));
      this.addType('Override', `/${path}`, `application/vnd.openxmlformats-officedocument.wordprocessingml.${kind}s+xml`);
    }
    // An id that no note and no left-over mark has.
    let id = 1;
    for (const m of (xmlOf(this.box(this.stories[0])) + xmlOf(rootOf(this.xml.get(path)!))).matchAll(new RegExp(`<w:${kind}(?:Reference)?\\s[^>]*?w:id="(\\d{1,9})"`, 'g'))) id = Math.max(id, Number(m[1]) + 1);
    this.addToRoot(path, mk(`w:${kind}`, { 'w:id': id }, op.text.split('\n').map((text, i) => this.notePara(kind, i ? text : ` ${text}`, i === 0))));
    const [left, , right] = this.cut(info.segs, op.at.o, op.at.o);
    const run = this.noteRun(kind, mk(`w:${kind}Reference`, { 'w:id': id }));
    this.insertSeg(op.at, { w: sharedWraps(left, right), r: { o: '<w:r>', pr: kid(run, 'w:rPr') }, n: [kid(run, `w:${kind}Reference`)!], obj: { kind: 'note', free: false, text: '', info: `${kind}:${id}` } });
    return { p: op.at.p, o: op.at.o + 1 };
  }

  private noteSet(op: Extract<DocxOp, { kind: 'noteSet' }>): void {
    if (this.track) throw blocked(NOT_TRACKED);
    const { kind, path, el } = this.noteAt(op.id);
    const old = paraLines(el);
    if (!old) throw blocked('This note holds more than text (for example a picture or a link). Change it in Word.');
    if (op.text === old.join('\n').trim().replace(/\v/g, '\n')) return;
    // (between the number and the text stands a space)
    const lead = /^\s*/.exec(old[0])![0];
    this.setLines(path, el, old, op.text.split('\n').map((text, i) => (i ? text : lead + text)), `w:${kind}Ref`, (text) => this.notePara(kind, text, false));
  }

  private noteDelete(id: string): DocxPos | undefined {
    const { el } = this.noteAt(id);
    if (findEl(el, (e) => e.n === 'w:commentReference')) throw blocked('This note has a comment. Delete it in Word.');
    let caret: DocxPos | undefined;
    const isIt = (s: Seg): boolean => s.obj?.kind === 'note' && s.obj.info === id;
    for (const ref of this.paras) {
      const { segs, pPr } = this.info(ref.el);
      const at = segs.findIndex(isIt);
      if (at < 0) continue;
      if (ref.lock) throw blocked(ref.lock);
      caret ??= { p: ref.el.id!, o: segsLen(segs.slice(0, at)) };
      this.setPara(ref, pPr, this.track ? this.joinDeleted(segs.flatMap((s) => (isIt(s) ? this.deleted([s], true) : [s]))) : segs.filter((s) => !isIt(s)));
    }
    this.dropNotes([id]);
    return caret;
  }

  /** The marks of notes in the text, also in tracked changes. */
  private noteMarks(): Set<string> {
    return new Set(Array.from(xmlOf(this.box(this.stories[0])).matchAll(/<w:(foot|end)noteReference\s[^>]*?w:id="(-?\d+)"/g), (m) => `${m[1]}note:${m[2]}`));
  }

  /** The notes whose mark went away go too. */
  private dropNotes(ids: Iterable<string>): void {
    const left = this.noteMarks();
    for (const id of ids) {
      const [kind, no] = id.split(':') as [NoteKind, string];
      const root = this.noteRoot(kind);
      const el = kids(root, `w:${kind}`).find((n) => attr(n, 'w:id') === no);
      if (root && el && !left.has(id) && !findEl(el, (e) => e.n === 'w:commentReference')) this.splice(this.notePart(kind)!, root, root.k.indexOf(el), 1);
    }
  }

  // ----- edits: fields and the table of contents -----

  private fieldInsert(op: Extract<DocxOp, { kind: 'fieldInsert' }>): DocxPos {
    const { info } = this.editable(op.at);
    const [left, , right] = this.cut(info.segs, op.at.o, op.at.o);
    const near = [...left].reverse().find((s) => s.r && s.t) ?? right.find((s) => s.r && s.t);
    const pr = near?.r!.pr && setProp(near.r!.pr, R_ORDER, 'w:rPrChange', null);
    const r: Run = { o: '<w:r>', pr: pr?.k.length ? pr : undefined };
    const now = new Date();
    const text = op.field === 'date' ? `${now.getDate()} ${now.toLocaleDateString(this.language(), { month: 'long' })} ${now.getFullYear()}` : String(op.field === 'pages' ? (this.pages()?.count ?? 1) : 1);
    const w = sharedWraps(left, right);
    const inner = fieldRuns({ page: 'PAGE', pages: 'NUMPAGES', date: 'DATE \\@ "d MMMM yyyy"' }[op.field], text).map((n): Seg => ({ w, r: { ...r }, n: [n] }));
    this.insertSeg(op.at, { w, inner, obj: { kind: 'field', free: false, text } });
    return { p: op.at.p, o: op.at.o + 1 };
  }

  private fieldDelete(at: DocxPos): DocxPos {
    const { ref, info } = this.editable(at);
    const [left, [seg], right] = this.cut(info.segs, at.o, Math.min(at.o + 1, info.len));
    if (!seg?.obj?.simple) throw blocked('Only page numbers and dates can be deleted here. Delete other fields in Word.');
    this.setPara(ref, info.pPr, this.track ? this.joinDeleted([...left, ...this.deleted([seg], true), ...right]) : [...left, ...right]);
    return at;
  }

  /** The language of the document, for the name of a month. */
  private language(): string {
    const rPr = kid(kid(kid(this.rootFor('styles').root, 'w:docDefaults'), 'w:rPrDefault'), 'w:rPr');
    try {
      return Intl.DateTimeFormat.supportedLocalesOf(attr(kid(rPr, 'w:lang'), 'w:val') ?? 'en-GB')[0] ?? 'en-GB';
    } catch {
      return 'en-GB';
    }
  }

  /** The pages as Word counted them when it saved the file; undefined when the file does not say it. */
  private pages(): { count: number; of: Map<XEl, number> } | undefined {
    const of = new Map<XEl, number>();
    let count = 1;
    const walk = (el: XEl, p: XEl | undefined): void => {
      for (const k of kids(el)) {
        if (k.n === 'w:lastRenderedPageBreak') count++;
        else if (k.n === 'w:t' && p && !of.has(p)) of.set(p, count);
        if (k.n !== 'w:drawing' && k.n !== 'w:pict' && k.n !== 'mc:AlternateContent') walk(k, k.n === 'w:p' ? k : p);
      }
    };
    walk(this.box(this.stories[0]), undefined);
    return count > 1 && !this.sections().some((s) => attr(kid(s, 'w:pgNumType'), 'w:start') !== undefined) ? { count, of } : undefined;
  }

  /** The fields TOC of the body: from the paragraph where one begins to the paragraph where it ends. */
  private contentsOf(): Contents[] {
    const out: Contents[] = [];
    const open: { from: Ref; begin: XEl; instr: string; done: boolean; many: boolean }[] = [];
    for (const ref of this.paras) {
      if (ref.story.kind !== 'body') break;
      const { field, segs } = this.info(ref.el);
      if (!open.length && !field[1] && !segs.some((s) => s.inner && !s.obj!.simple)) continue;
      const walk = (el: XEl, run: XEl): void => {
        for (const k of kids(el)) {
          const at = open[open.length - 1];
          const type = k.n === 'w:fldChar' ? attr(k, 'w:fldCharType') : undefined;
          if (type === 'begin') {
            if (at && !at.done) at.many = true;
            open.push({ from: ref, begin: run, instr: '', done: false, many: false });
          } else if (type === 'separate' && at) at.done = true;
          else if (type === 'end' && at) {
            open.pop();
            // (`\\c` and `\\a`: a table of figures)
            if (/^\s*TOC(\s|$)/i.test(at.instr) && !/\\[ac]/i.test(at.instr)) out.push({ from: at.from, to: ref, begin: at.begin, end: run, instr: at.instr, odd: at.many });
          } else if (k.n === 'w:instrText' && at && !at.done) at.instr += k.k.map((x) => (typeof x === 'string' ? unescXml(x) : '')).join('');
          else if (k.n !== 'w:drawing' && k.n !== 'w:pict' && k.n !== 'mc:AlternateContent') walk(k, k.n === 'w:r' ? k : run);
        }
      };
      walk(ref.el, ref.el);
    }
    return out;
  }

  private contents(op: Extract<DocxOp, { kind: 'contents' }>): DocxPos | undefined {
    const all = this.contentsOf();
    if (op.what === 'insert') {
      if (all.length) throw blocked('This document has a table of contents already. Use Update table of contents.');
      const { ref, info } = this.editable(op.at);
      if (ref.story.kind !== 'body') throw blocked('A table of contents stands in the text of the document, not in a header or footer.');
      const entries = this.contentsLines(' TOC \\o "1-3" \\h \\z \\u ', [], new Map());
      const text = (s: string): Seg => ({ w: NO_WRAP, r: { o: '<w:r>' }, t: s });
      const title = this.newPara(undefined, mk('w:pPr', {}, [mk('w:pStyle', { 'w:val': this.ensureStyle('TOC Heading') })]), [text('Contents')]);
      const end = this.newPara(undefined, undefined, []);
      const sdt = mk('w:sdt', {}, [
        mk('w:sdtPr', {}, [mk('w:id', { 'w:val': 1_000_000 + this.newId() }), mk('w:docPartObj', {}, [mk('w:docPartGallery', { 'w:val': CONTENTS_GALLERY }), mk('w:docPartUnique')])]),
        mk('w:sdtContent', {}, [title, ...entries, withKids(end, [mk('w:r', {}, [mk('w:fldChar', { 'w:fldCharType': 'end' })])])]),
      ]);
      // At the start of a line it stands before it.
      if (!op.at.o && info.len) {
        this.assertNoJoin(ref.box, ref.box.k.indexOf(ref.el));
        this.splice(ref.story.path, ref.box, ref.box.k.indexOf(ref.el), 0, sdt);
      } else this.insertBlock(ref, info, sdt);
      return op.at;
    }
    if (!all.length) throw blocked('This document has no table of contents.');
    if (op.what === 'update') {
      for (const c of all) this.contentsUpdate(c, all);
      return undefined;
    }
    const at = this.paras.findIndex((r) => r.el.id === op.at.p);
    const it = all.length === 1 ? all[0] : all.find((c) => at >= this.paras.indexOf(c.from) && at <= this.paras.indexOf(c.to));
    if (!it) throw blocked('This document has more than one table of contents. Put the cursor into the one that you want to delete.');
    this.contentsDelete(it);
    return undefined;
  }

  /** The parts of a table of contents; refused when it holds more than entries. */
  private contentsParts({ from, to, begin, end, odd }: Contents): { at: number; count: number; before: XNode[]; after: XNode[]; marks: XNode[]; entry: boolean } {
    const unusual = (): EngineRefusal => blocked('This table of contents has an unusual form. Update or delete it in Word.');
    const { box } = from;
    const at = box.k.indexOf(from.el);
    const list = box.k.slice(at, box.k.indexOf(to.el) + 1);
    const [b, e] = [from.el.k.indexOf(begin), to.el.k.indexOf(end)];
    if (odd || to.box !== box || b < 0 || e < 0 || fieldTypes(end).pop() !== 'end' || !isEl(end.k[end.k.length - 1])) throw unusual();
    if (list.some((n) => isEl(n) && n.n !== 'w:p' && !MARKS.has(n.n)) || list.some((n) => n !== to.el && kid(kid(n as XEl, 'w:pPr'), 'w:sectPr'))) throw unusual();
    const text = xmlOf(...list);
    if (/<w:(ins|del|moveFrom|moveTo|pPrChange|rPrChange)[\s>/]/.test(text)) throw blocked('This table of contents has tracked changes. Accept or reject them first.');
    if (/<w:(commentReference|footnoteReference|endnoteReference)[\s/>]/.test(text)) throw blocked('This table of contents has a comment or a note. Change it in Word.');
    const no = (k: XNode): boolean => !(isEl(k) && k.n === 'w:pPr');
    const before = from.el.k.slice(0, b).filter(no);
    if (before.some((k) => isEl(k) && !MARKS.has(k.n))) throw unusual();
    const after = to.el.k.slice(e + 1);
    const rest = from === to ? from.el.k.slice(b, e) : [...from.el.k.slice(b), ...list.slice(1, -1), ...to.el.k.slice(0, e).filter(no)];
    const entry = from !== to && Boolean(plainText(mk('x', {}, to.el.k.slice(0, e).filter(no))));
    return { at, count: list.length, before, after, marks: halfMarks(mk('x', {}, rest)), entry };
  }

  private contentsUpdate(it: Contents, all: readonly Contents[]): void {
    const { before, after, marks, entry } = this.contentsParts(it);
    const { box } = it.from;
    const old = box.k.slice(box.k.indexOf(it.from.el), box.k.indexOf(it.to.el) + 1).filter((n): n is XEl => isEl(n) && n.n === 'w:p');
    // The page numbers that Word wrote, and the look of every level.
    const known = new Map<string, string>();
    const looks = new Map<string, XEl>();
    for (const p of old) {
      const pPr = kid(p, 'w:pPr');
      const style = wval(pPr, 'w:pStyle');
      if (style && !looks.has(style) && p !== it.to.el) looks.set(style, setProp(setProp(pPr!, P_ORDER, 'w:sectPr', null), P_ORDER, 'w:rPr', null));
      const page = [...xmlOf(p).matchAll(/PAGEREF\s+(_Toc\d+)[\s\S]*?"separate"[\s\S]*?<w:t[^>]*>([^<]{1,20})<\/w:t>/g)];
      for (const [, name, no] of page) known.set(name, no);
    }
    const lines = this.contentsLines(it.instr, all, known, looks);
    const at = box.k.indexOf(it.from.el); // (a new bookmark in a heading does not move it)
    const count = box.k.indexOf(it.to.el) + 1 - at;
    const [first] = lines;
    lines[0] = withKids(first, [first.k[0], ...before, ...marks, ...first.k.slice(1)]);
    const end = mk('w:r', {}, [mk('w:fldChar', { 'w:fldCharType': 'end' })]);
    const pPr = kid(it.to.el, 'w:pPr');
    if ((entry || it.from === it.to) && !after.some((k) => isEl(k) && !MARKS.has(k.n)) && !kid(pPr, 'w:sectPr')) {
      const last = lines[lines.length - 1];
      lines[lines.length - 1] = withKids(last, [...last.k, end, ...after]);
    } else lines.push(withKids(it.to.el, [...(pPr ? [pPr] : []), end, ...after]));
    this.splice(it.from.story.path, box, at, count, ...lines);
  }

  private contentsDelete(it: Contents): void {
    const { at, count, before, after, marks } = this.contentsParts(it);
    const { path } = it.from.story;
    // The block that Word makes: the title goes too.
    const up = pathTo(this.box(this.stories[0]), it.from.el);
    const i = up.findIndex((e) => e.n === 'w:sdt' && attr(findEl(kid(e, 'w:sdtPr') ?? e, (x) => x.n === 'w:docPartGallery'), 'w:val') === CONTENTS_GALLERY);
    if (i > 0) {
      const [box, sdt] = [up[i - 1], up[i]];
      const place = box.k.indexOf(sdt);
      const next = box.k.slice(place + 1).find(isEl);
      if (/<w:(sectPr|commentReference|footnoteReference|endnoteReference|ins|del)[\s/>]/.test(xmlOf(sdt))) throw blocked('This table of contents holds more than its lines. Delete it in Word.');
      this.splice(path, box, place, 1, ...halfMarks(sdt), ...(next?.n === 'w:p' ? [] : [this.newPara(undefined, undefined, [])]));
      return;
    }
    const { box } = it.from;
    const pPr = kid(it.to.el, 'w:pPr');
    const stays = [...before, ...marks, ...after];
    const last = !box.k.some((k, n) => isEl(k) && k.n === 'w:p' && (n < at || n >= at + count));
    const keep = last || kid(pPr, 'w:sectPr') || stays.some(isEl);
    this.splice(path, box, at, count, ...(keep ? [withKids(it.to.el, [...(pPr ? [pPr] : []), ...stays])] : []));
  }

  /** The lines of a table of contents for the headings of now; the field begins in the first one and is not closed. */
  private contentsLines(instr: string, all: readonly Contents[], known: ReadonlyMap<string, string>, looks: ReadonlyMap<string, XEl> = new Map()): XEl[] {
    const flags = new Map(Array.from(instr.matchAll(/\\([^\s"])(?:\s*("[^"]*"|[^\s\\"]+))?/g), (m) => [m[1].toLowerCase(), (m[2] ?? '').replace(/"/g, '')]));
    if ([...flags.keys()].some((f) => !'ohzuwx*'.includes(f))) throw blocked('This table of contents has special options that FileStudio does not know. Update it in Word.');
    const [from, to] = (/^\d-\d$/.test(flags.get('o') ?? '') ? flags.get('o')! : flags.has('o') ? '1-9' : '1-0').split('-').map(Number);
    const outline = flags.has('u') ? (flags.has('o') ? [from, to] : [1, 9]) : [1, 0];
    const inside = (i: number): boolean => all.some((c) => i >= this.paras.indexOf(c.from) && i <= this.paras.indexOf(c.to));
    const heads: { ref: Ref; level: number; label: string; text: string }[] = [];
    this.paras.forEach((ref, i) => {
      if (ref.story.kind !== 'body' || inside(i)) return;
      const { styleId, segs, numId } = this.info(ref.el);
      const byName = Number(/^heading ([1-9])$/i.exec(this.styles.byId.get(styleId ?? '')?.name ?? '')?.[1] ?? 0);
      const byOutline = this.outlineOf(ref.el, styleId);
      const level = byName >= from && byName <= to ? byName : byOutline >= outline[0] && byOutline <= outline[1] ? byOutline : 0;
      const text = segs.map((s) => s.t ?? (s.obj?.info === 'del' || s.obj?.kind === 'note' ? '' : (s.obj?.text ?? ''))).join('').replace(/\s+/g, ' ').trim();
      if (level && text) heads.push({ ref, level, text, label: numId !== undefined && /[\p{L}\p{N}]/u.test(ref.label ?? '') ? ref.label! : '' });
    });
    if (!heads.length) throw blocked('There are no headings for a table of contents. Give your headings the style Heading 1, 2 or 3 first.');
    const pages = this.pages();
    const names = new Set(Array.from(this.stories.map((s) => xmlOf(this.box(s))).join('').matchAll(/<w:bookmarkStart\s[^>]*?w:name="([^"]*)"/g), (m) => m[1]));
    const run = (...k: XNode[]): XEl => mk('w:r', {}, [mk('w:rPr', {}, [mk('w:noProof')]), ...k]);
    let free = 200_000_000;
    return heads.map(({ ref, level, label, text }, i) => {
      let name = attr(findEl(ref.el, (e) => e.n === 'w:bookmarkStart' && /^_Toc\d+$/.test(attr(e, 'w:name') ?? '')), 'w:name');
      const page = known.get(name ?? '') ?? pages?.of.get(ref.el) ?? '';
      if (!name) {
        do name = `_Toc${++free}`;
        while (names.has(name));
        const id = this.newId();
        const pPr = kid(ref.el, 'w:pPr');
        this.replaceBlock(ref, [withKids(ref.el, [...(pPr ? [pPr] : []), mk('w:bookmarkStart', { 'w:id': id, 'w:name': name }), ...ref.el.k.filter((k) => k !== pPr), mk('w:bookmarkEnd', { 'w:id': id })])]);
      }
      const style = this.ensureStyle(`toc ${level}`);
      const tab = (val: string, pos: number, dots = false): XEl => mk('w:tab', { 'w:val': val, ...(dots ? { 'w:leader': 'dot' } : {}), 'w:pos': pos });
      const pPr = looks.get(style) ?? mk('w:pPr', {}, [mk('w:pStyle', { 'w:val': style }), mk('w:tabs', {}, [...(label ? [tab('left', 480 * level)] : []), tab('right', Math.round(this.textWidth() * 20), true)])]);
      const line = [...(label ? textNodes(`${label}\t`) : []), ...textNodes(`${text}\t`)].map((n) => run(n));
      line.push(...fieldRuns(`PAGEREF ${name} \\h`, String(page)).map((n) => run(n)));
      const whole = flags.has('h') ? [mk('w:hyperlink', { 'w:anchor': name, 'w:history': 1 }, line)] : line;
      const el = this.newPara(undefined, pPr, []);
      const begin = i ? [] : fieldRuns(instr.trim(), '', true).slice(0, 3).map((n) => mk('w:r', {}, [n]));
      return withKids(el, [pPr, ...begin, ...whole]);
    });
  }

  /** The outline level (1–9) of a paragraph, from itself or its style; 0 = body text. */
  private outlineOf(p: XEl, styleId: string | undefined): number {
    const seen = new Set<string>();
    let level = wval(kid(p, 'w:pPr'), 'w:outlineLvl');
    for (let id = styleId; level === undefined && id && !seen.has(id); id = this.styles.byId.get(id)?.basedOn) {
      seen.add(id);
      level = this.styles.byId.get(id)?.outline;
    }
    const n = int(level) ?? 9;
    return n >= 0 && n < 9 ? n + 1 : 0;
  }

  // ----- edits: track changes -----
  // The switch is the setting of Word in the document (w:trackRevisions). With it, inserted text stands in w:ins, deleted text stays in
  // w:del as one locked position, and the old format is kept in the ...Change elements. New text comes BEFORE the text it replaces, so
  // that a place in it is the same on the page and here.

  private isTracked(): boolean {
    return onOff(kid(this.rootFor('settings').root, 'w:trackRevisions')) === true;
  }

  private readTrack(): void {
    const on = this.isTracked();
    if (on === this.track) return;
    this.track = on;
    this.infos = new WeakMap();
    this.htmls = new WeakMap();
  }

  private setTrack(on: boolean): void {
    let { path, root } = this.rootFor('settings');
    if (!path || !root) {
      if (!on) return;
      path = this.beside('settings.xml');
      if (this.hasPart(path)) throw blocked('The settings of this document cannot be read, so Track changes cannot be switched on here.');
      this.addPart(path, { xml: `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\r\n<w:settings xmlns:w="${W_NS}"></w:settings>` });
      this.addRel(this.main, 'settings', 'settings.xml');
      this.addType('Override', `/${path}`, 'application/vnd.openxmlformats-officedocument.wordprocessingml.settings+xml');
      root = rootOf(this.xml.get(path)!);
    }
    if (root.n !== 'w:settings' || attr(root, 'xmlns:w') !== W_NS) throw blocked('The settings of this document use unusual names, so Track changes cannot be switched here.');
    const old = kid(root, 'w:trackRevisions');
    if (old) this.splice(path, root, root.k.indexOf(old), 1, ...(on ? [mk('w:trackRevisions')] : []));
    else if (on) {
      if (!root.c) return this.addToRoot(path, mk('w:trackRevisions'));
      const at = root.k.reduce<number>((n, k, i) => (isEl(k) && BEFORE_TRACK.has(k.n) ? i + 1 : n), 0);
      this.splice(path, root, at, 0, mk('w:trackRevisions'));
    }
  }

  /** The attributes of a new tracked change. */
  /** A new id for a change or a bookmark. */
  private newId(): number {
    if (!this.lastRev) for (const s of this.stories) for (const m of xmlOf(this.box(s)).matchAll(/\sw:id="(\d{1,9})"/g)) this.lastRev = Math.max(this.lastRev, Number(m[1]));
    return ++this.lastRev;
  }

  private rev(): Record<string, string | number> {
    return { 'w:id': this.newId(), 'w:author': this.author, 'w:date': wordNow() };
  }

  private isOwnMark(el: XEl | undefined): boolean {
    return el?.n === 'w:ins' && attr(el, 'w:author') === this.author;
  }

  /** Is this text an insertion of this user? Then it can go without a trace. */
  private isOwn(s: Seg): boolean {
    return s.w.some((w) => this.isOwnMark(w.el));
  }

  private paraMark(pPr: XEl | undefined, kind: 'w:ins' | 'w:del'): XEl | undefined {
    return kid(kid(pPr, 'w:rPr'), kind);
  }

  /** Puts a piece into an insertion of this user: the one beside it, else a new one. */
  private ownSeg(seg: Seg, left: readonly Seg[] = [], right: readonly Seg[] = []): Seg {
    const out = seg.w.filter((w) => w.el.n !== 'w:ins');
    const near = [[...left].reverse().find(segLen), right.find(segLen)].map((s) => s?.w).find((w) => w?.length === out.length + 1 && this.isOwnMark(w[out.length].el) && out.every((x, i) => x === w[i]));
    const w = near ?? [...out, { el: mk('w:ins', this.rev()), head: [] }];
    return { ...seg, w, ...(seg.inner ? { inner: seg.inner.map((x) => ({ ...x, w })) } : {}) };
  }

  /** New text: in an insertion, without the format change of its neighbour. */
  private newTracked(seg: Seg, base: Seg | undefined, left: readonly Seg[], right: readonly Seg[]): Seg {
    let r = seg.r!;
    if (!base) {
      // Only deleted text around it: its format goes on.
      const gone = [...[...left].reverse(), ...right].find((s) => s.obj?.info === 'del')?.n?.[0];
      const pr = isEl(gone) ? kid(findEl(gone, (e) => e.n === 'w:r'), 'w:rPr') : undefined;
      if (pr && !r.pr) r = { o: '<w:r>', pr, fresh: true };
    }
    if (kid(r.pr, 'w:rPrChange')) {
      const pr = setProp(r.pr!, R_ORDER, 'w:rPrChange', null);
      r = { o: '<w:r>', pr: pr.k.length ? pr : undefined, fresh: true };
    }
    return this.ownSeg({ ...seg, r }, left, right);
  }

  /** The pieces as deleted text. An own insertion goes away; marks stay in their place. */
  private deleted(gone: readonly Seg[], free = false): Seg[] {
    const out: Seg[] = [];
    let group: Seg[] = [];
    const flush = (): void => {
      if (!group.length) return;
      const bare = group.map((s): Seg => ({ ...s, w: NO_WRAP, ...(s.inner ? { inner: s.inner.map((x) => ({ ...x, w: NO_WRAP })) } : {}) }));
      out.push({ w: group[0].w, n: [mk('w:del', this.rev(), writeSegs(bare).flatMap(noSimpleField).map(toDeleted))], obj: { kind: 'revision', free: false, text: group.map((s) => s.t ?? s.obj!.text).join(''), info: 'del' } });
      group = [];
    };
    for (const s of gone) {
      if (!segLen(s)) {
        const keep = s.n?.some((n) => isEl(n) && n.n !== 'w:lastRenderedPageBreak' && n.n !== 'w:proofErr');
        if (!keep) continue;
        flush();
        out.push(s);
      } else if (s.obj?.kind === 'revision' && s.obj.info === 'del') {
        flush();
        out.push(s);
      } else if (s.obj && !s.obj.free && !free) this.drop([s]);
      else if (!this.isOwn(s)) {
        if (group.length && !sameWraps(group[0].w, s.w)) flush();
        group.push(s);
      }
    }
    flush();
    return out;
  }

  /** Deletions of this user that stand side by side are one. */
  private joinDeleted(segs: readonly Seg[]): Seg[] {
    const own = (s: Seg | undefined): XEl | undefined => {
      const el = s?.obj?.info === 'del' ? s.n?.[0] : undefined;
      return isEl(el) && el.n === 'w:del' && attr(el, 'w:author') === this.author ? el : undefined;
    };
    const out: Seg[] = [];
    for (const s of segs) {
      const last = out[out.length - 1];
      const [a, b] = [own(last), own(s)];
      if (a && b && sameWraps(last.w, s.w)) out[out.length - 1] = { ...last, n: [withKids(a, [...a.k, ...b.k])], obj: { ...last.obj!, text: last.obj!.text + s.obj!.text } };
      else out.push(s);
    }
    return out;
  }

  /** Run properties after a change, with the old ones in w:rPrChange. */
  private trackRun(before: XEl | undefined, after: XEl | undefined): XEl | undefined {
    const own = (pr: XEl | undefined): XEl[] => kids(pr).filter((k) => !/^w:(ins|del|moveFrom|moveTo|rPrChange)$/.test(k.n));
    if (xmlOf(...own(before)) === xmlOf(...own(after))) return before;
    const change = kid(before, 'w:rPrChange');
    const same = change && xmlOf(...own(kid(change, 'w:rPr'))) === xmlOf(...own(after));
    const k = [...kids(before).filter((x) => /^w:(ins|del|moveFrom|moveTo)$/.test(x.n)), ...own(after), ...(same ? [] : [change ?? mk('w:rPrChange', this.rev(), [mk('w:rPr', {}, own(before))])])];
    return k.length ? withKids(before ?? mk('w:rPr'), k) : undefined;
  }

  /** Paragraph properties after a change, with the old ones in w:pPrChange. A paragraph that this user inserted has no old ones. */
  private trackProps(before: XEl | undefined, after: XEl | undefined): XEl | undefined {
    const [was, now] = [ownProps(before), ownProps(after)];
    if (xmlOf(...was) === xmlOf(...now) || this.isOwnMark(this.paraMark(before, 'w:ins'))) return after;
    const change = kid(before, 'w:pPrChange');
    if (change && xmlOf(...ownProps(kid(change, 'w:pPr'))) === xmlOf(...now)) return this.pProp(after, 'w:pPrChange', null);
    return this.pProp(after, 'w:pPrChange', change ?? mk('w:pPrChange', this.rev(), [mk('w:pPr', {}, was)]));
  }

  /** The properties of a new paragraph: its mark is an insertion. */
  private freshProps(pPr: XEl | undefined): XEl {
    const mark = kids(kid(pPr, 'w:rPr')).filter((k) => !/^w:(ins|del|moveFrom|moveTo|rPrChange)$/.test(k.n));
    const own = this.pProp(this.pProp(pPr, 'w:pPrChange', null), 'w:sectPr', null);
    return this.pProp(own, 'w:rPr', mk('w:rPr', {}, [mk('w:ins', this.rev()), ...mark]))!;
  }

  private setBlockProps(ref: Ref, pPr: XEl | undefined): void {
    this.replaceBlock(ref, [withKids(ref.el, [...(pPr ? [pPr] : []), ...ref.el.k.filter((k) => !(isEl(k) && k.n === 'w:pPr'))])]);
  }

  private trackRowDelete(path: string, row: Ref): void {
    const mark = rowMark(row.el);
    if (mark?.n === 'w:del') return;
    if (this.isOwnMark(mark)) {
      this.splice(path, row.box, row.box.k.indexOf(row.el), 1);
      return;
    }
    const old = kid(row.el, 'w:trPr');
    const next = setProp(old ?? mk('w:trPr'), TR_ORDER, 'w:del', mk('w:del', this.rev()));
    const at = old ? row.el.k.indexOf(old) : row.el.k.findIndex((k) => isEl(k) && k.n !== 'w:tblPrEx');
    this.splice(path, row.el, at, old ? 1 : 0, next);
  }

  /** `replaceText` with the switch on: deleted text and deleted paragraph marks stay, marked as deleted. */
  private replaceTracked(from: DocxPos, to: DocxPos, text: string, format?: DocxFormat, raw = false): DocxPos | undefined {
    const a = this.editable(from);
    const b = this.editable(to);
    if (b.ref.at < a.ref.at || (a.ref === b.ref && to.o < from.o)) throw invalid();
    const lines = text.split('\n');
    if (lines.length > MAX_NEW_PARAS) throw blocked(`This text has more than ${MAX_NEW_PARAS.toLocaleString('en-US')} paragraphs. Paste it in smaller pieces.`);
    const same = a.ref === b.ref;
    if (same && from.o === to.o && text === '\n' && !raw && this.enter(a.ref, a.info, from.o)) return this.enterCaret;
    const { box } = a.ref;
    if (box !== b.ref.box) throw blocked('The selection starts and ends in different table cells or parts of the document. Select text inside one of them.');
    const [at, end] = [box.k.indexOf(a.ref.el), box.k.indexOf(b.ref.el)];

    type Item = { el: XEl; pPr?: XEl; segs: Seg[] };
    const out: XNode[] = [];
    const write = (x: Item): void => {
      out.push(withKids(x.el, [...(x.pPr ? [x.pPr] : []), ...writeSegs(this.joinDeleted(x.segs))]));
    };
    const [left, gone, rest] = this.cut(a.info.segs, from.o, same ? to.o : a.info.len);
    const dead = this.deleted(gone);
    const like = gone.find((s) => s.t !== undefined && s.r);
    const inTable = this.inStyledTable(a.ref);
    const seg = (t: string, l: readonly Seg[], r: readonly Seg[]): Seg[] => (t ? [this.newText(a.info, l, r, like, t, format, inTable)] : []);
    let cur: Item;
    let caret: DocxPos;
    if (lines.length === 1) {
      cur = { el: a.ref.el, pPr: a.info.pPr, segs: [...left, ...seg(text, left, [...dead, ...rest]), ...dead, ...rest] };
      caret = { p: from.p, o: from.o + text.length };
    } else {
      write({ el: a.ref.el, pPr: this.freshProps(a.info.pPr), segs: [...left, ...seg(lines[0], left, [])] });
      const run = this.newText(a.info, left, [...dead, ...rest], like, lines.slice(1).join('') || 'x', format, inTable).r!;
      const later = this.pProp(a.info.pPr, 'w:pageBreakBefore', null);
      const line = (t: string): Seg[] => (t ? [this.ownSeg({ w: NO_WRAP, r: run, t })] : []);
      for (const t of lines.slice(1, -1)) write({ el: this.newPara(a.ref.el, undefined, []), pPr: this.freshProps(later), segs: line(t) });
      const last = lines[lines.length - 1];
      cur = { el: this.newPara(a.ref.el, undefined, []), pPr: this.trackProps(a.info.pPr, later), segs: [...line(last), ...dead, ...rest] };
      caret = { p: cur.el.id!, o: last.length };
    }
    // The other paragraphs of the selection.
    for (let i = at + 1, loose: XNode[] = []; i <= end; i++) {
      const node = box.k[i];
      if (!isEl(node) || MARKS.has(node.n)) {
        loose.push(node);
        continue;
      }
      const ref = node.id === undefined ? undefined : this.refs.get(node.id);
      if (ref?.kind === 'tbl') throw blocked('The selection contains a table. With Track changes on, delete the table with Table, Delete table, and the text around it alone.');
      if (ref?.kind !== 'p' || ref.lock) throw blocked(ref?.lock ?? LOCKED_BLOCK);
      const info = this.info(node);
      if (kid(cur.pPr, 'w:sectPr')) throw blocked('The selection contains a section break. It holds the page settings, so FileStudio keeps it.');
      const [lead, mid, tail] = i === end ? this.cut(info.segs, 0, to.o) : [[], info.segs, []];
      const next: Item = { el: node, pPr: info.pPr, segs: [...lead, ...this.deleted(mid), ...tail] };
      const marks = loose.map((n): Seg => ({ w: NO_WRAP, n: [n] }));
      if (this.isOwnMark(this.paraMark(cur.pPr, 'w:ins'))) {
        // An own paragraph mark goes away: the two are one again, with the format that a split had changed.
        const old = kid(kid(next.pPr, 'w:pPrChange'), 'w:pPr');
        const back = old && xmlOf(...ownProps(old)) === xmlOf(...ownProps(cur.pPr));
        cur = { el: cur.el, pPr: back ? settleProps(next.pPr!, false) : next.pPr, segs: [...cur.segs, ...marks, ...next.segs] };
      } else if (this.isOwnMark(this.paraMark(next.pPr, 'w:ins')) && next.segs.every((s) => !segLen(s) || this.isOwn(s))) {
        cur = { el: cur.el, pPr: cur.pPr, segs: [...cur.segs, ...marks, ...next.segs] };
      } else {
        if (!this.paraMark(cur.pPr, 'w:del')) {
          const mark = kid(cur.pPr, 'w:rPr');
          const ins = kids(mark).filter((k) => k.n === 'w:ins');
          cur.pPr = this.pProp(cur.pPr, 'w:rPr', withKids(mark ?? mk('w:rPr'), [...ins, mk('w:del', this.rev()), ...kids(mark).filter((k) => k.n !== 'w:ins')]));
        }
        write(cur);
        out.push(...loose);
        cur = next;
      }
      loose = [];
    }
    write(cur);
    this.splice(a.ref.story.path, box, at, end - at + 1, ...out);
    return caret;
  }


  /** One change at a place, with the switch on: inserted text, a changed format, a paragraph mark, a row. */
  private revisionAt(at: DocxPos, accept: boolean): DocxPos {
    const { ref, info } = this.editable(at);
    let o = 0;
    let hit: Seg | undefined;
    for (const s of info.segs) {
      const len = segLen(s);
      const change = s.w.some((w) => w.el.n === 'w:ins') || kid(s.r?.pr, 'w:rPrChange');
      if (len && change && o <= at.o && at.o <= o + len && (!hit || at.o < o + len)) hit = s;
      o += len;
    }
    const path = ref.story.path;
    if (hit) {
      const ins = hit.w.find((w) => w.el.n === 'w:ins')?.el;
      let el: XEl;
      if (ins) {
        const swap = (e: XEl): XEl =>
          withKids(e, e.k.flatMap((k) => {
            if (k === ins) return accept ? ins.k : marksIn(ins);
            const next = isEl(k) && /^w:(hyperlink|smartTag|customXml)$/.test(k.n) ? swap(k) : k;
            return isEl(next) && next.n === 'w:hyperlink' && !next.k.some(isEl) ? [] : [next];
          }));
        el = swap(ref.el);
      } else {
        const r: Run = { o: hit.r!.o, pr: settleProps(hit.r!.pr!, accept) };
        el = withKids(ref.el, [...(info.pPr ? [info.pPr] : []), ...writeSegs(info.segs.map((s) => (s.r === hit!.r ? { ...s, r } : s)))]);
      }
      this.checkFields(ref.el, el);
      this.replaceBlock(ref, [el]);
      return { p: at.p, o: Math.min(at.o, segsLen(readSegs(el, true))) };
    }
    const mark = kids(kid(info.pPr, 'w:rPr')).filter((k) => k.n === 'w:ins' || k.n === 'w:del').pop();
    if (mark && at.o === info.len) {
      if ((mark.n === 'w:ins') === accept) {
        const rPr = kid(info.pPr, 'w:rPr')!;
        const k = rPr.k.filter((x) => x !== mark);
        this.setBlockProps(ref, this.pProp(info.pPr, 'w:rPr', k.length ? withKids(rPr, k) : null));
        return at;
      }
      // The mark goes away: the text goes on in the next paragraph.
      const from = ref.box.k.indexOf(ref.el);
      const to = ref.box.k.findIndex((k, i) => i > from && isEl(k) && !MARKS.has(k.n));
      const next = ref.box.k[to];
      if (!isEl(next) || next.n !== 'w:p' || this.refs.get(this.idOf(next))?.lock) throw blocked('After this paragraph comes no other text. Use "Accept all" or "Reject all".');
      const pPr = kid(next, 'w:pPr');
      const el = withKids(ref.el, [...(pPr ? [pPr] : []), ...ref.el.k.filter((k) => k !== info.pPr), ...ref.box.k.slice(from + 1, to), ...next.k.filter((k) => k !== pPr)]);
      this.splice(path, ref.box, from, to - from + 1, el);
      return at;
    }
    if (kid(info.pPr, 'w:pPrChange')) {
      this.setBlockProps(ref, settleProps(info.pPr!, accept));
      return at;
    }
    for (let up = ref.up; up; up = up.up) {
      const row = up.kind === 'tr' ? rowMark(up.el) : undefined;
      if (!row) continue;
      if ((row.n === 'w:ins') !== accept) {
        const table = up.up!;
        if (table.sub.length === 1) return this.removeTable(table) ?? at;
        this.assertRemovable([up]);
        this.splice(path, up.box, up.box.k.indexOf(up.el), 1);
        const near = (table.sub[table.sub.indexOf(up) + 1] ?? table.sub[table.sub.indexOf(up) - 1]).sub[0]?.sub[0]?.el;
        return near ? { p: this.idOf(near), o: 0 } : at;
      }
      const trPr = kid(up.el, 'w:trPr')!;
      this.splice(path, up.el, up.el.k.indexOf(trPr), 1, withKids(trPr, trPr.k.filter((k) => k !== row)));
      return at;
    }
    throw invalid('There is no tracked change at this place any more. Nothing was changed.');
  }

  // ----- edits: tracked changes -----

  private revision(op: Extract<DocxOp, { kind: 'revision' }>): DocxPos | undefined {
    const notes = this.noteMarks();
    const caret = this.settleOp(op);
    this.dropNotes(notes);
    return caret;
  }

  private settleOp(op: Extract<DocxOp, { kind: 'revision' }>): DocxPos | undefined {
    const accept = op.what === 'accept';
    if (op.at) {
      const { ref, info } = this.editable(op.at);
      let o = 0;
      const index = info.segs.findIndex((s) => {
        if (o === op.at!.o && s.obj?.kind === 'revision') return true;
        o += segLen(s);
        return false;
      });
      const seg = info.segs[index];
      if (!seg && this.track) return this.revisionAt(op.at, accept);
      if (!seg) throw invalid('There is no tracked change at this place any more. Nothing was changed.');
      const node = seg.n?.[0];
      if (seg.obj!.info !== 'format' && isEl(node) && node.n.startsWith('w:move')) throw blocked('A moved text has two places. Use "Accept all" or "Reject all".');
      const next: Seg = seg.obj!.info === 'format' ? { w: seg.w, r: { o: seg.r!.o, pr: settleProps(seg.r!.pr!, accept) }, n: seg.n } : { w: seg.w, n: settle(node!, accept) };
      const el = withKids(ref.el, [...(info.pPr ? [info.pPr] : []), ...writeSegs(info.segs.map((s, i) => (i === index ? next : s)))]);
      this.checkFields(ref.el, el);
      this.replaceBlock(ref, [el]);
      return op.at;
    }
    if (this.paras.some((r) => r.lock && this.info(r.el).revisions)) throw blocked('Some tracked changes are inside a content control or another protected part. Accept or reject them in Word.');
    const refs = (): Set<string> => new Set(Array.from(xmlOf(this.box(this.stories[0])).matchAll(/<w:commentReference\s[^>]*?w:id="(\d+)"/g), (m) => m[1]));
    const before = refs();
    for (const story of this.stories) {
      const box = this.box(story);
      const next = settleBlocks(box.k, accept, (a, b) => this.checkFields(a, b));
      if (next.some((n, i) => n !== box.k[i]) || next.length !== box.k.length) {
        if (!next.some((n) => isEl(n) && n.n === 'w:p')) next.splice(next.findIndex((n) => isEl(n) && n.n === 'w:sectPr') >>> 0, 0, this.newPara(undefined, undefined, []));
        this.splice(story.path, box, 0, box.k.length, ...next);
      }
    }
    // The comments of a row or table that went away go with it.
    const after = refs();
    for (const id of before) if (!after.has(id) && kids(this.commentRoot('comments'), 'w:comment').some((c) => attr(c, 'w:id') === id)) this.commentDelete(id);
    return undefined;
  }

  private checkFields(before: XEl, after: XEl): void {
    if (fieldBalance(before).join() !== fieldBalance(after).join()) throw blocked('A tracked change cuts a field (for example a page number) in two. Accept or reject it in Word.');
  }

  // ----- edits: entry points -----

  apply(op: DocxOp): Promise<EngineStep<DocxChange> | null> {
    if (this.track && NOT_TRACKED_OPS.has(op.kind)) return Promise.reject(blocked(NOT_TRACKED));
    switch (op.kind) {
      case 'text': {
        const label = !op.text ? 'Delete' : op.text === '\n' ? 'New Paragraph' : 'Typing';
        return this.run(label, op.to, () => this.replaceText(op.from, op.to, op.text, op.format));
      }
      case 'paste':
        return this.run('Paste', op.to, () => this.paste(op));
      case 'format':
        return this.run('Format', undefined, () => this.format(op)); // (no caret for these: the page keeps its selection, also after an undo)
      case 'para':
        return this.run('Paragraph Format', undefined, () => this.paraFormat(op.ps, op.set));
      case 'list':
        return this.run('List', undefined, () => this.list(op));
      case 'replaceAll':
        return this.run('Replace All', undefined, () => this.replaceAll(op));
      case 'tableInsert':
        return this.run('Insert Table', op.at, () => this.tableInsert(op));
      case 'tableEdit':
        return this.run('Table', undefined, () => this.tableEdit(op));
      case 'cellMerge':
        return this.run('Merge Cells', op.from, () => this.cellMerge(op));
      case 'cellSplit':
        return this.run('Split Cell', op.from, () => this.cellSplit(op));
      case 'cellShade':
        return this.run('Cell Colour', undefined, () => this.cellShade(op));
      case 'cellBorders':
        return this.run('Borders', undefined, () => this.cellBorders(op));
      case 'formatPaste':
        return this.run('Paste Format', undefined, () => this.formatPaste(op));
      case 'case':
        return this.run('Change Case', undefined, () => this.changeCase(op));
      case 'commentAdd':
        return this.run('Add Comment', undefined, () => this.commentAdd(op));
      case 'commentSet':
        return this.run('Change Comment', undefined, () => this.commentSet(op));
      case 'commentDelete':
        return this.run('Delete Comment', undefined, () => this.commentDelete(op.id));
      case 'commentReply':
        return this.run('Answer Comment', undefined, () => this.commentReply(op));
      case 'commentDone':
        return this.run(op.done ? 'Resolve Comment' : 'Reopen Comment', undefined, () => this.commentDone(op));
      case 'noteAdd':
        return this.run(op.note === 'footnote' ? 'Insert Footnote' : 'Insert Endnote', op.at, () => this.noteAdd(op));
      case 'noteSet':
        return this.run('Change Note', undefined, () => this.noteSet(op));
      case 'noteDelete':
        return this.run('Delete Note', undefined, () => this.noteDelete(op.id));
      case 'fieldInsert':
        return this.run(op.field === 'date' ? 'Insert Date' : 'Insert Page Number', op.at, () => this.fieldInsert(op));
      case 'fieldDelete':
        return this.run('Delete Field', { p: op.at.p, o: op.at.o + 1 }, () => this.fieldDelete(op.at));
      case 'contents':
        return this.run({ insert: 'Insert Table of Contents', update: 'Update Table of Contents', delete: 'Delete Table of Contents' }[op.what], op.at, () => this.contents(op));
      case 'pictureInsert':
        return this.run('Insert Picture', op.at, () => this.pictureInsert(op));
      case 'picturePaste':
        return this.run('Paste Picture', op.at, () => this.picturePaste(op));
      case 'pictureSet':
        return this.run('Change Picture', undefined, () => this.pictureSet(op));
      case 'pictureDelete':
        return this.run('Delete Picture', op.at, () => {
          this.pictureAt(op.at);
          return this.replaceText(op.at, { p: op.at.p, o: op.at.o + 1 }, '');
        });
      case 'link':
        return this.run(op.url === null ? 'Remove Link' : 'Link', op.to, () => this.link(op));
      case 'bookmarkAdd':
        return this.run('Add Bookmark', undefined, () => this.bookmarkAdd(op));
      case 'bookmarkDelete':
        return this.run('Delete Bookmark', undefined, () => this.bookmarkDelete(op.name));
      case 'pageSetup':
        return this.run('Page Setup', undefined, () => this.pageSetup(op));
      case 'pageBreak':
        return this.run('Page Break', op.at, () => this.pageBreak(op.at));
      case 'line':
        return this.run('Horizontal Line', op.at, () => this.line(op.at));
      case 'headerAdd':
        return this.run(op.which === 'header' ? 'Add Header' : 'Add Footer', undefined, () => this.headerAdd(op.which));
      case 'revision':
        return this.run(op.what === 'accept' ? 'Accept Change' : 'Reject Change', op.at, () => this.revision(op));
      case 'track':
        return this.run(op.on ? 'Track Changes On' : 'Track Changes Off', undefined, () => this.setTrack(op.on));
    }
  }

  parse(raw: Record<string, unknown>): DocxOp {
    return parseDocxOp(raw);
  }

  // ----- questions -----

  /**
   * { kind: 'state', from, to } -> DocxState (for the toolbar)
   * { kind: 'find', find, matchCase?, wholeWord? } -> { matches: { p, from, to }[], more } (at most 10,000)
   * { kind: 'count', from?, to? } -> { words, chars, charsNoSpaces, paragraphs } of the body or the range
   * { kind: 'image', path } (data-img) -> { type, data } or null
   * { kind: 'pictureCopy', at } -> the number for 'picturePaste', or null
   * { kind: 'formatCopy', from, to } -> the number for 'formatPaste'
   * { kind: 'bookmark', name } -> the place where it starts, or null
   * { kind: 'page', at } -> DocxPage
   * { kind: 'author', name } -> true; the name in the next tracked changes
   */
  async read(query: Record<string, unknown>): Promise<unknown> {
    switch (query.kind) {
      case 'state':
        return this.state(readPos(query.from), readPos(query.to));
      case 'find': {
        const list = this.matches(readFind(query), 10_001);
        return { matches: list.slice(0, 10_000).map((m) => ({ p: m.ref.el.id!, from: m.from, to: m.to })), more: list.length > 10_000 };
      }
      case 'count':
        return this.count(query.from === undefined ? undefined : readPos(query.from), query.to === undefined ? undefined : readPos(query.to));
      case 'image':
        return this.image(String(query.path));
      case 'pictureCopy':
        return this.pictureCopy(readPos(query.at));
      case 'formatCopy':
        return this.formatCopy(readPos(query.from), readPos(query.to));
      case 'bookmark':
        return this.bookmarkPlace(cleanText(query.name, 2000));
      case 'page':
        return this.page(readPos(query.at));
      case 'author':
        this.author = cleanText(query.name, 255).replace(/\s+/g, ' ').trim() || 'Author';
        return true;
      default:
        throw invalid();
    }
  }

  private async image(path: string): Promise<{ type: string; data: Uint8Array } | null> {
    // Only pictures: the page cannot read other parts through this.
    const ext = /\.([a-z]+)$/i.exec(path)?.[1].toLowerCase() ?? '';
    const type = ({ png: 'image/png', jpg: 'image/jpeg', jpeg: 'image/jpeg', gif: 'image/gif', bmp: 'image/bmp', webp: 'image/webp', svg: 'image/svg+xml', avif: 'image/avif', ico: 'image/x-icon' } as Record<string, string>)[ext];
    if (!type) return null;
    const added = this.bin.get(path);
    const entry = added ? undefined : this.zip.get(path);
    if (!added && !entry) return null;
    return { type, data: new Uint8Array(added ?? (await readEntry(this.zip, entry!))) };
  }

  private state(from: DocxPos, to: DocxPos): DocxState {
    const looks: RunLook[] = [];
    const links: (string | undefined)[] = [];
    const paras: ParaInfo[] = [];
    const [first, last] = [this.para(from), this.para(to)];
    for (let i = Math.min(first.ref.at, last.ref.at); i <= Math.max(first.ref.at, last.ref.at); i++) {
      const ref = this.paras[i];
      const info = this.info(ref.el);
      paras.push(info);
      let [a, b] = [ref === first.ref ? from.o : 0, ref === last.ref ? to.o : info.len];
      if (from.p === to.p && a === b) [a, b] = a > 0 ? [a - 1, a] : [0, Math.min(1, info.len)]; // the character that new text follows
      let o = 0;
      for (const s of info.segs) {
        const len = segLen(s);
        if (len && o < b && o + len > a) {
          if (s.t !== undefined && s.r) {
            const look = this.runLook(info, s.r, this.cellRun(ref));
            const text = s.t.slice(Math.max(0, a - o), b - o);
            const asian = ASIAN_RE.test(text);
            if (!asian || NOT_ASIAN_RE.test(text)) looks.push(look);
            if (asian) looks.push({ ...look, font: look.asian === '' ? look.font : look.asian });
          }
          links.push(this.linkOf(ref.story, s.w));
        }
        o += len;
      }
      if (!info.len) looks.push({ ...this.styles.under(info.styleId, undefined, this.cellRun(ref)), ...readRunLook(this.markFormat(info), this.fonts) });
    }
    if (!looks.length) looks.push(this.styles.under(paras[0].styleId, undefined));
    const one = <T, V>(list: readonly T[], get: (x: T) => V): V | null => {
      const v = get(list[0]);
      return list.every((x) => get(x) === v) ? v : null;
    };
    const listOf = (p: ParaInfo): 'bullet' | 'number' | 'none' => (p.numId === undefined ? 'none' : this.lists.get(p.numId)?.levels[p.lvl]?.fmt === 'bullet' ? 'bullet' : 'number');
    const p = paras[0];
    return {
      bold: one(looks, (l) => Boolean(l.b)),
      italic: one(looks, (l) => Boolean(l.i)),
      underline: one(looks, (l) => Boolean(l.u)),
      strike: one(looks, (l) => Boolean(l.strike)),
      color: one(looks, (l) => l.color ?? ''),
      highlight: one(looks, (l) => l.hl ?? ''),
      vert: one(looks, (l) => l.vert ?? ''),
      font: one(looks, (l) => l.font ?? 'Times New Roman'),
      size: one(looks, (l) => l.size ?? 10),
      link: links.length ? (one(links, (l) => l ?? '') || null) : null,
      style: one(paras, (x) => this.styleKey(x.styleId)),
      align: one(paras, (x) => visualAlign(x.look)),
      list: one(paras, listOf),
      level: one(paras, (x) => x.lvl),
      indentLeft: p.look.left ?? 0,
      indentRight: p.look.right ?? 0,
      indentFirst: p.look.first ?? 0,
      before: one(paras, (x) => x.look.before ?? 0),
      after: one(paras, (x) => x.look.after ?? 0),
      line: one(paras, (x) => x.look.line ?? 1),
      cells: this.cellState(from, to),
    };
  }

  private cellState(from: DocxPos, to: DocxPos): DocxState['cells'] {
    const area = this.cellArea(from, to);
    if (!area) return null;
    const { grid, y0, y1, x0, x1 } = area;
    const list = grid.rows.slice(y0, y1 + 1).flat().filter((c) => c.merge !== 'more' && c.from >= x0 && c.from <= x1);
    const fills = list.map((c) => fillOf(c.tc));
    return { ids: list.map((c) => this.idOf(c.tc)), rows: y1 - y0 + 1, cols: x1 - x0 + 1, fill: fills.every((f) => f === fills[0]) ? fills[0] : null };
  }

  private count(from?: DocxPos, to?: DocxPos): { words: number; chars: number; charsNoSpaces: number; paragraphs: number } {
    const out = { words: 0, chars: 0, charsNoSpaces: 0, paragraphs: 0 };
    const [first, last] = from && to ? [this.para(from).ref, this.para(to).ref] : [undefined, undefined];
    for (const ref of this.paras) {
      if (first && last ? ref.at < first.at || ref.at > last.at : ref.story.kind !== 'body') continue;
      let segs = this.info(ref.el).segs;
      if (first && last) segs = this.cut(segs, ref === first ? from!.o : 0, Math.max(ref === last ? to!.o : segsLen(segs), ref === first ? from!.o : 0))[1];
      const text = segs.map((s) => s.t ?? (s.obj && s.obj.info !== 'del' ? s.obj.text : '')).join('').replace(/\u00ad/g, '');
      if (!text.trim()) continue;
      out.paragraphs++;
      const cjk = text.match(/[\u3040-\u30ff\u3400-\u9fff\uf900-\ufaff]/g)?.length ?? 0;
      out.words += cjk + (text.replace(/[\u3040-\u30ff\u3400-\u9fff\uf900-\ufaff]/g, ' ').match(/\S+/g)?.length ?? 0);
      out.chars += Array.from(text.replace(/[\t\v]/g, (c) => (c === '\t' ? c : ''))).length;
      out.charsNoSpaces += Array.from(text.replace(/\s/g, '')).length;
    }
    return out;
  }

  // ----- save -----

  snapshot(): EngineSnapshot {
    const changed = new Map<string, string>();
    const added = new Map<string, string | Uint8Array>(this.bin);
    for (const [name, part] of this.xml) {
      if (part.base !== undefined && !this.touched.has(name)) continue;
      let text = this.texts.get(name);
      if (text === undefined) this.texts.set(name, (text = xmlOf(part.doc)));
      if (part.base === undefined) added.set(name, text);
      else if (text !== part.base) changed.set(name, text);
    }
    const look = [...this.shown.own.values()];
    return new DocxSnapshot(this.base, this.zip, changed, added, look, this.main);
  }

  /** For DocxSnapshot.verify: the look of every block, in document order. */
  looks(): string[] {
    return [...this.shown.own.values()];
  }
}

/** Pairs of marks (bookmark, comment, permission) that were complete in the file stay complete, in the right order; no comment loses its place. */
function checkMarks(before: string, after: string, name: string): void {
  const read = (xml: string): { pairs: Map<string, string>; refs: Set<string> } => {
    const pairs = new Map<string, string>();
    const refs = new Set<string>();
    for (const [, kind, end, id] of xml.matchAll(/<w:(bookmark|commentRange|perm|commentReference)(Start|End|)(?=\s)[^>]*?\sw:id="([^"]*)"/g)) {
      if (!end) refs.add(id);
      else pairs.set(`${kind} ${id}`, (pairs.get(`${kind} ${id}`) ?? '') + end);
    }
    return { pairs, refs };
  };
  const a = read(before);
  const b = read(after);
  for (const [key, now] of b.pairs) {
    const old = a.pairs.get(key);
    if (now !== 'StartEnd' && now !== old && (old === undefined || old === 'StartEnd')) throw new Error(`the ${key} is not complete in ${name}`);
  }
  // A comment goes only together with both ends of its range.
  for (const id of a.refs) if (!b.refs.has(id) && b.pairs.has(`commentRange ${id}`)) throw new Error(`the comment ${id} has no reference in ${name}`);
}

const withoutIds = (html: string): string => html.replace(/ data-b="\d+"/g, '').replace(/\0\d+\0/g, '\0');

/** The parts at one moment, as text. */
class DocxSnapshot implements EngineSnapshot {
  constructor(
    private readonly base: Uint8Array,
    private readonly zip: ZipPackage,
    private readonly changed: ReadonlyMap<string, string>,
    private readonly added: ReadonlyMap<string, string | Uint8Array>,
    private readonly look: readonly string[],
    private readonly main: string,
  ) {}

  async build(o: EngineRunOptions): Promise<EngineBuild> {
    const parts = { changed: [...this.changed.keys()], added: [...this.added.keys()], removed: [] };
    if (!parts.changed.length && !parts.added.length) return { bytes: this.base, parts };
    const bytesOf = (v: string | Uint8Array): Uint8Array => (typeof v === 'string' ? Buffer.from(v, 'utf8') : v);
    const { bytes } = await writeZip(this.zip, new Map([...this.changed].map(([name, text]) => [name, [bytesOf(text)]])), {
      added: [...this.added].map(([name, v]) => ({ name, parts: [bytesOf(v)] })),
      onYield: o.onYield,
    });
    return { bytes, parts };
  }

  async verify(bytes: Uint8Array, o: EngineRunOptions): Promise<void> {
    const zip = parseZip(bytes);
    const names = new Set(zip.entries.map((e) => e.name.toLowerCase()));
    if (names.size !== this.zip.entries.length + this.added.size) throw new Error('the saved file has a different number of parts');
    for (const [name, want] of [...this.changed, ...this.added]) {
      const entry = zip.get(name);
      if (!entry) throw new Error(`the part ${name} is missing in the saved file`);
      const data = await readEntry(zip, entry, o.onYield);
      if (Buffer.compare(data, typeof want === 'string' ? Buffer.from(want, 'utf8') : want) !== 0) throw new Error(`the part ${name} differs in the saved file`);
      if (typeof want === 'string') checkXml(want, name);
    }
    for (const [name, text] of this.changed) {
      const entry = this.zip.get(name);
      if (entry) checkMarks((await readEntry(this.zip, entry, o.onYield)).toString('utf8'), text, name);
    }
    await this.verifyLinks(zip, names);
    if (o.purpose === 'backup') return;
    o.onYield();
    const again = (await DocxEngine.open(bytes, false)).looks();
    if (again.length !== this.look.length) throw new Error(`the saved file has ${again.length} blocks instead of ${this.look.length}`);
    again.forEach((html, i) => {
      if (withoutIds(html) !== withoutIds(this.look[i])) throw new Error(`block ${i + 1} differs in the saved file`);
    });
  }

  /** New relationships point to parts that exist and have a content type; the changed XML uses only known relationship ids. */
  private async verifyLinks(zip: ZipPackage, names: ReadonlySet<string>): Promise<void> {
    const textOf = async (name: string, from = zip): Promise<string | undefined> => {
      const entry = from.get(name);
      return entry && (await readEntry(from, entry)).toString('utf8');
    };
    const types = parseX((await textOf('[Content_Types].xml')) ?? '').k.find(isEl);
    for (const name of this.added.keys()) {
      const ext = /\.([^./]+)$/.exec(name)?.[1].toLowerCase();
      if (!kids(types).some((t) => (attr(t, 'PartName') ?? '').toLowerCase() === `/${name.toLowerCase()}` || (ext && attr(t, 'Extension')?.toLowerCase() === ext))) throw new Error(`the part ${name} has no content type`);
    }
    const idsIn = (xml: string): Set<string> => new Set(Array.from(xml.matchAll(/\sr:(?:id|embed|link|pict|dm|lo|qs|cs)="([^"]*)"/g), (m) => m[1]));
    for (const [name, text] of [...this.changed, ...this.added]) {
      if (typeof text !== 'string') continue;
      if (/\.rels$/i.test(name)) {
        const from = name.replace(/_rels\/([^/]*)\.rels$/, '$1');
        const known = new Set(kids(parseX((await textOf(name, this.zip)) ?? '').k.find(isEl)).map((r) => attr(r, 'Id')));
        const seen = new Set<string | undefined>();
        for (const r of kids(parseX(text).k.find(isEl))) {
          const id = attr(r, 'Id');
          if (seen.has(id)) throw new Error(`the relationship ${id} is there twice`);
          seen.add(id);
          if (!known.has(id) && attr(r, 'TargetMode') !== 'External' && !names.has(resolveTarget(from, attr(r, 'Target') ?? '').toLowerCase())) throw new Error(`the relationship ${id} points to a missing part`);
        }
      } else if (name === this.main || /\/(header|footer)[^/]*\.xml$/i.test(name)) {
        const rels = new Set(kids(parseX((await textOf(relsPathOf(name))) ?? '').k.find(isEl)).map((r) => attr(r, 'Id')));
        const before = idsIn((await textOf(name, this.zip)) ?? '');
        for (const id of idsIn(text)) if (!rels.has(id) && !before.has(id)) throw new Error(`the relationship ${id} is missing`);
      }
    }
  }
}

// ----- helpers of the edits -----

/** Alignment as seen on the page: in a right-to-left paragraph "left" and "right" of the file are mirrored. */
function visualAlign(look: ParaLook): 'left' | 'center' | 'right' | 'justify' {
  if (look.jc === 'center') return 'center';
  if (look.jc === 'both' || look.jc === 'distribute') return 'justify';
  return (look.jc === 'right' || look.jc === 'end') !== Boolean(look.bidi) ? 'right' : 'left';
}

interface GridCell {
  tc: XEl;
  /** First grid column. */
  from: number;
  span: number;
  merge?: 'start' | 'more';
}

/** The cells of the rows on the column grid. */
function readGrid(rows: readonly XEl[], tbl?: XEl): { widths: number[]; rows: GridCell[][] } {
  const out = rows.map((tr) => {
    let at = Math.min(63, Math.max(0, int(wval(kid(tr, 'w:trPr'), 'w:gridBefore')) ?? 0)); // (a broken number would make a column for each)
    const cells: GridCell[] = [];
    const walk = (el: XEl): void => {
      for (const tc of kids(el)) {
        if (tc.n === 'w:sdt' || tc.n === 'w:sdtContent' || tc.n === 'w:customXml') walk(tc);
        if (tc.n !== 'w:tc') continue;
        const pr = kid(tc, 'w:tcPr');
        const span = Math.min(63, Math.max(1, int(wval(pr, 'w:gridSpan')) ?? 1));
        const v = kid(pr, 'w:vMerge');
        cells.push({ tc, from: at, span, merge: v ? (attr(v, 'w:val') === 'restart' ? 'start' : 'more') : undefined });
        at += span;
      }
    };
    walk(tr);
    return cells;
  });
  // A "goes on" cell without a start above it is a start itself.
  out.forEach((row, y) => {
    for (const c of row) if (c.merge === 'more' && !out[y - 1]?.some((d) => d.merge && d.from === c.from)) c.merge = 'start';
  });
  const cols = Math.max(0, ...out.map((row) => (row.length ? row[row.length - 1].from + row[row.length - 1].span : 0)));
  const widths = kids(kid(tbl, 'w:tblGrid'), 'w:gridCol').slice(0, cols).map((c) => Math.max(0, int(attr(c, 'w:w')) ?? 0));
  const usual = widths.length ? Math.round(widths.reduce((n, w) => n + w, 0) / widths.length) : 0;
  while (widths.length < cols) widths.push(usual);
  return { widths, rows: out };
}

/** A block of table cells: rows y0..y1 and grid columns x0..x1. */
interface CellArea {
  table: Ref;
  grid: ReturnType<typeof readGrid>;
  y0: number;
  y1: number;
  x0: number;
  x1: number;
}

/** How many rows a cell goes down. */
function rowsOf(grid: ReturnType<typeof readGrid>, y: number, c: GridCell): number {
  let rows = 1;
  if (c.merge) while (grid.rows[y + rows]?.some((d) => d.merge === 'more' && d.from === c.from)) rows++;
  return rows;
}

/** One line of w:tblBorders / w:tcBorders; "start" and "end" are the new names of "left" and "right". */
function borderOf(el: XEl | undefined, name: string): XEl | undefined {
  return kid(el, `w:${name}`) ?? (name === 'left' ? kid(el, 'w:start') : name === 'right' ? kid(el, 'w:end') : undefined);
}

/** Sets (null: removes) one line of a cell. */
function withLine(tcPr: XEl, name: 'top' | 'bottom' | 'left' | 'right', line: XEl | null): XEl {
  let all = kid(tcPr, 'w:tcBorders') ?? mk('w:tcBorders');
  if (name === 'left' || name === 'right') all = setProp(all, BORDER_ORDER, name === 'left' ? 'w:start' : 'w:end', null);
  // (the element of another cell can have the other name)
  all = setProp(all, BORDER_ORDER, `w:${name}`, line && { ...line, n: `w:${name}`, o: line.o.replace(/^<[^\s/>]+/, `<w:${name}`), c: line.c && `</w:${name}>` });
  return setProp(tcPr, TC_ORDER, 'w:tcBorders', all.k.length ? all : null);
}

/** The colour of a cell, '' = none. */
function fillOf(tc: XEl): string {
  const fill = attr(kid(kid(tc, 'w:tcPr'), 'w:shd'), 'w:fill') ?? '';
  return /^[0-9a-f]{6}$/i.test(fill) ? fill.toUpperCase() : '';
}

const lightness = (hex: string): number => (parseInt(hex.slice(0, 2), 16) * 299 + parseInt(hex.slice(2, 4), 16) * 587 + parseInt(hex.slice(4, 6), 16) * 114) / 1000;

/** What a cell gets from its table and the style of the table. */
interface CellLook {
  top: XEl | null;
  bottom: XEl | null;
  left: XEl | null;
  right: XEl | null;
  fill: string;
  run: RunLook;
}

/** Colour and lines of a cell as attributes. The page draws a thin line in its own colour where nothing is said; data-none: sides without a line. */
function cellCss(grid: ReturnType<typeof readGrid>, y: number, c: GridCell, rows: number, table: CellLook): string {
  const css: string[] = [];
  const fill = kid(kid(c.tc, 'w:tcPr'), 'w:shd') ? fillOf(c.tc) : table.fill;
  const { b, i, color: ink, caps, smallCaps } = table.run;
  if (b) css.push('font-weight:700');
  if (i) css.push('font-style:italic');
  if (ink) css.push(`color:#${ink}`);
  if (caps) css.push('text-transform:uppercase');
  else if (smallCaps) css.push('font-variant:small-caps');
  if (fill) css.push(`background-color:#${fill}`);
  const end = grid.rows[y + rows - 1].find((d) => d.from === c.from)!;
  let none = '';
  for (const side of ['top', 'right', 'bottom', 'left'] as const) {
    const own = borderOf(kid(kid((side === 'bottom' ? end : c).tc, 'w:tcPr'), 'w:tcBorders'), side);
    const line = own ?? table[side];
    const val = line ? (attr(line, 'w:val') ?? 'nil') : 'nil';
    if (val === 'nil' || val === 'none') {
      none += side[0];
      continue;
    }
    const color = attr(line!, 'w:color') ?? '';
    const px = val === 'double' ? 3 : Math.min(8, Math.max(1, Math.round((int(attr(line!, 'w:sz')) ?? 4) / 6)));
    if (px > 1) css.push(`border-${side}-width:${px}px`);
    if (/^(double|dotted|dash)/.test(val)) css.push(`border-${side}-style:${val === 'double' ? 'double' : val === 'dotted' ? 'dotted' : 'dashed'}`);
    // (a black line follows the theme)
    if (/^[0-9a-f]{6}$/i.test(color) && lightness(color) >= 48) css.push(`border-${side}-color:#${color.toUpperCase()}`);
    else if (px > 1) css.push(`border-${side}-color:var(--fs-ink)`);
  }
  return `${fill ? ` class="${lightness(fill) < 128 ? 'docx-fill docx-fill-dark' : 'docx-fill'}"` : ''}${none ? ` data-none="${none}"` : ''}${css.length ? ` style="${css.join(';')}"` : ''}`;
}

// ----- helpers: format painter and case -----

/** What the format painter takes from a run: everything but the language, hidden text and what belongs to the place. */
const PAINT_RUN = new Set(R_ORDER.filter((n) => !/^w:(noProof|snapToGrid|vanish|webHidden|specVanish|fitText|rtl|cs|lang|eastAsianLayout|oMath)$/.test(n)));
/** What a paragraph keeps when the format of another one is painted on it. */
const PARA_OWN = new Set(['w:framePr', 'w:pageBreakBefore', 'w:divId', 'w:cnfStyle', 'w:rPr', 'w:sectPr', 'w:pPrChange']);

/** The text with the letters from a to b in another case. The length never changes: "\u00df" stays, because "SS" are two letters. */
function caseOf(text: string, a: number, b: number, to: DocxCase, turkic = false): string {
  const change = (s: string, up: boolean): string => (up ? s.toLocaleUpperCase(turkic ? 'tr' : 'en') : s.toLocaleLowerCase(turkic ? 'tr' : 'en'));
  const cased = (s: string, up: boolean): string => {
    const full = change(s, up);
    if (full.length === s.length) return full;
    return Array.from(s, (c) => {
      const x = change(c, up);
      return x.length === c.length ? x : c;
    }).join('');
  };
  const part = text.slice(a, b);
  const put = (s: string): string => text.slice(0, a) + s + text.slice(b);
  if (to === 'upper' || to === 'lower') return put(cased(part, to === 'upper'));
  if (to === 'toggle') return put(Array.from(part, (c) => cased(c, c === c.toLowerCase())).join(''));
  const starts = to === 'title' ? /(?<![\p{L}\p{M}\p{N}]|\p{L}['\u2019])\p{L}/gu : /(?<=^[^\p{L}\p{N}]*|[.!?\u2026][^\p{L}\p{N}\s]*\s[^\p{L}\p{N}]*)\p{L}/gu;
  return put(cased(part, false)).replace(starts, (c: string, at: number) => (at >= a && at < b ? cased(c, true) : c));
}

// ----- helpers: comments -----

/** The comments, their answers, their ids and their dates. */
const COMMENT_PARTS = ['comments', 'commentsExtended', 'commentsIds', 'commentsExtensible'];
/** The names of the bookmarks that start in this element (itself too). A text box has its text twice: the second is for old versions of Word. */
function bookmarksIn(el: XEl): string[] {
  if (el.n === 'mc:Fallback') return [];
  if (el.n === 'w:bookmarkStart') return [attr(el, 'w:name') ?? ''].filter(Boolean);
  return el.k.flatMap((k) => (isEl(k) ? bookmarksIn(k) : []));
}

const COMMENT_MARK_RE = /^w:comment(RangeStart|RangeEnd|Reference)$/;

/** An attribute with any prefix (w14:, w15:, w16cid:). */
const localAttr = (el: XEl | undefined, name: string): string | undefined => (el ? new RegExp(`\\s[\\w.-]+:${name}\\s*=\\s*["']([^"']*)["']`).exec(el.o)?.[1] : undefined);

/** A comment is known by the id of its last paragraph. */
const paraIdOf = (comment: XEl): string | undefined => localAttr(kids(comment, 'w:p').pop(), 'paraId');

/** The text of each paragraph of a comment or note; undefined when there is more than text. */
function paraLines(comment: XEl): string[] | undefined {
  const ps = kids(comment);
  if (!ps.length || ps.some((p) => p.n !== 'w:p')) return undefined;
  const list = ps.map((p) => readSegs(p));
  return list.some((segs) => segs.some((s) => s.obj)) ? undefined : list.map(segsText);
}

/** The links around both neighbours of a place. */
function sharedWraps(left: readonly Seg[], right: readonly Seg[]): Wrap[] {
  const [prev, next] = [[...left].reverse().find(segLen), right.find(segLen)];
  const out: Wrap[] = [];
  if (prev && next && !prev.inner && !next.inner) for (let i = 0; i < prev.w.length && prev.w[i] === next.w[i]; i++) out.push(prev.w[i]);
  return out;
}

/** The element without the marks of these comments (the same object when it has none). */
function withoutComments(el: XEl, ids: ReadonlySet<string>): XEl {
  let changed = false;
  const k = el.k.flatMap((node): XNode[] => {
    if (!isEl(node)) return [node];
    if (COMMENT_MARK_RE.test(node.n) && ids.has(attr(node, 'w:id') ?? '')) {
      changed = true;
      return [];
    }
    const next = withoutComments(node, ids);
    if (next === node) return [node];
    changed = true;
    return next.n === 'w:r' && !next.k.some((x) => isEl(x) && x.n !== 'w:rPr') ? [] : [next];
  });
  return changed ? { ...el, k } : el;
}

/** Size in points: one given side keeps the proportions; without any, at most `max` wide. */
function fitPicture(w: number, h: number, width: number | undefined, height: number | undefined, max: number): [number, number] {
  if (width !== undefined && height !== undefined) return [width, height];
  if (width !== undefined) return [width, (h * width) / w];
  if (height !== undefined) return [(w * height) / h, height];
  return w > max ? [max, (h * max) / w] : [w, h];
}

// ----- helpers: fields and the table of contents -----

const CONTENTS_GALLERY = 'Table of Contents';

/** A field TOC: `begin` and `end` are the children of the paragraphs that hold its marks. `odd`: a field stands in its instruction. */
interface Contents {
  from: Ref;
  to: Ref;
  begin: XEl;
  end: XEl;
  instr: string;
  odd: boolean;
}

/** The contents of the runs of a field. `dirty`: Word counts it again when it opens the file. */
function fieldRuns(instr: string, text: string, dirty = false): XEl[] {
  const char = (type: string): XEl => mk('w:fldChar', { 'w:fldCharType': type, ...(dirty && type === 'begin' ? { 'w:dirty': 'true' } : {}) });
  return [char('begin'), mk('w:instrText', { 'xml:space': 'preserve' }, [escText(` ${instr} `)]), char('separate'), ...(text ? [mk('w:t', {}, [escText(text)])] : []), char('end')];
}

const fieldTypes = (run: XEl): (string | undefined)[] => kids(run, 'w:fldChar').map((k) => attr(k, 'w:fldCharType'));

/** The elements from `root` down to `el`. */
function pathTo(root: XEl, el: XEl): XEl[] {
  if (root === el) return [root];
  for (const k of kids(root)) {
    const rest = pathTo(k, el);
    if (rest.length) return [root, ...rest];
  }
  return [];
}

// ----- helpers: track changes -----

const NOT_TRACKED = 'FileStudio cannot mark this as a change. Switch Track changes off first (menu Changes), then do it.';
const NOT_TRACKED_OPS = new Set<DocxOp['kind']>(['cellMerge', 'cellSplit', 'cellShade', 'cellBorders', 'contents', 'pageSetup']);
/** The settings that stand before w:trackRevisions. */
const BEFORE_TRACK = new Set('writeProtection view zoom removePersonalInformation removeDateAndTime doNotDisplayPageBoundaries displayBackgroundShape printPostScriptOverText printFractionalCharacterWidth printFormsData embedTrueTypeFonts embedSystemFonts saveSubsetFonts saveFormsData mirrorMargins alignBordersAndEdges bordersDoNotSurroundHeader bordersDoNotSurroundFooter gutterAtTop hideSpellingErrors hideGrammaticalErrors activeWritingStyle proofState formsDesign attachedTemplate linkStyles stylePaneFormatFilter stylePaneSortMethod documentType mailMerge revisionView'.split(' ').map((n) => `w:${n}`));

/** The time of the clock on the wall with a Z, as Word writes it. */
function wordNow(): string {
  const now = new Date();
  return new Date(now.getTime() - now.getTimezoneOffset() * 60_000).toISOString().replace(/\.\d+Z$/, 'Z');
}

function revTitle(what: string, el: XEl): string {
  const [who, when] = [attr(el, 'w:author') ?? '', (attr(el, 'w:date') ?? '').replace('T', ' ').replace(/(:\d\d)?(\.\d+)?Z?$/, '')];
  return `${what}${who ? ` by ${who}` : ''}${when ? `, ${when}` : ''}`;
}

/** The insertion or deletion of a table row. */
const rowMark = (tr: XEl): XEl | undefined => kids(kid(tr, 'w:trPr')).filter((k) => k.n === 'w:ins' || k.n === 'w:del').pop();

/** What w:pPrChange keeps: the properties without the paragraph mark and the section. */
const ownProps = (pPr: XEl | undefined): XEl[] => kids(pPr).filter((k) => !/^w:(rPr|sectPr|pPrChange)$/.test(k.n));

/** w:del cannot hold a w:fldSimple: the same field in runs. */
function noSimpleField(node: XNode): XNode[] {
  if (!isEl(node) || node.n !== 'w:fldSimple') return [node];
  const pr = kid(findEl(node, (e) => e.n === 'w:r'), 'w:rPr');
  return fieldRuns((attr(node, 'w:instr') ?? '').trim(), plainText(node)).map((k) => mk('w:r', {}, [...(pr ? [pr] : []), k]));
}

/** Run content as it stands in w:del. (A text box in a picture keeps its text.) */
function toDeleted(node: XNode): XNode {
  if (!isEl(node) || /^(w:(drawing|pict|object)|mc:AlternateContent)$/.test(node.n)) return node;
  const other = node.n === 'w:t' ? 'w:delText' : node.n === 'w:instrText' ? 'w:delInstrText' : undefined;
  if (other) return { ...node, n: other, o: node.o.replace(node.n, other), c: node.c && `</${other}>` };
  return { ...node, k: node.k.map(toDeleted), id: undefined };
}

/** Accepts or rejects the change of a w:rPr / w:pPr. */
function settleProps(pr: XEl, accept: boolean): XEl | undefined {
  const change = pr.k.find((k): k is XEl => isEl(k) && /^w:[rp]PrChange$/.test(k.n));
  if (!change) return pr.k.length ? pr : undefined;
  const own = pr.k.filter((k) => k !== change);
  const old = kid(change, pr.n);
  const k = accept ? own : pr.n === 'w:pPr' ? [...(old?.k ?? []), ...own.filter((x) => isEl(x) && (x.n === 'w:rPr' || x.n === 'w:sectPr'))] : (old?.k ?? []);
  return k.length ? withKids(pr, k) : undefined;
}

/** Accepts or rejects every tracked change in a node inside a paragraph. */
function settle(node: XNode, accept: boolean): XNode[] {
  if (!isEl(node)) return [node];
  const all = (el: XEl): XNode[] => el.k.flatMap((k) => settle(k, accept));
  switch (node.n) {
    case 'w:ins':
    case 'w:moveTo':
    case 'w:del':
    case 'w:moveFrom': {
      const stays = (node.n === 'w:ins' || node.n === 'w:moveTo') === accept;
      return stays ? all(node) : marksIn(node);
    }
    case 'w:moveFromRangeStart':
    case 'w:moveFromRangeEnd':
    case 'w:moveToRangeStart':
    case 'w:moveToRangeEnd':
      return [];
    case 'w:delText':
      return accept ? [node] : [{ ...node, n: 'w:t', o: node.o.replace('w:delText', 'w:t'), c: node.c && '</w:t>' }];
    case 'w:delInstrText':
      return accept ? [node] : [{ ...node, n: 'w:instrText', o: node.o.replace('w:delInstrText', 'w:instrText'), c: node.c && '</w:instrText>' }];
    case 'w:rPr': {
      const pr = settleProps(node, accept);
      return pr ? [pr] : [];
    }
    default: {
      if (TRACK_RE.test(node.n)) throw blocked('This document has a kind of tracked change that FileStudio cannot accept or reject. Use Word for it.');
      const k = all(node);
      if (node.n === 'w:hyperlink' && kids(node).length && !k.some(isEl)) return []; // a link that was inserted
      return k.length === node.k.length && k.every((x, i) => x === node.k[i]) ? [node] : [withKids(node, k)];
    }
  }
}

/** Bookmarks, permissions and comment marks inside content that goes away. */
function marksIn(el: XEl): XNode[] {
  return kids(el).flatMap((k) => {
    if (/^w:(bookmark|commentRange|perm)(Start|End)$/.test(k.n)) return [k];
    if (k.n === 'w:r' && kid(k, 'w:commentReference')) return [withKids(k, k.k.filter((x) => isEl(x) && (x.n === 'w:rPr' || x.n === 'w:commentReference')))];
    return marksIn(k);
  });
}

/** Bookmarks, comments and permissions with only one end in a row or table that goes away. */
function halfMarks(el: XEl): XNode[] {
  const all = marksIn(el).filter((k): k is XEl => isEl(k) && /^w:(bookmark|commentRange|perm)(Start|End)$/.test(k.n));
  const key = (k: XEl): string => k.n.replace(/(Start|End)$/, '') + attr(k, 'w:id');
  return all.filter((k) => all.filter((x) => key(x) === key(k)).length === 1);
}

/** Accepts or rejects the changes in a list of blocks, with removed paragraph marks and table rows. */
function settleBlocks(blocks: readonly XNode[], accept: boolean, check: (before: XEl, after: XEl) => void): XNode[] {
  const out: XNode[] = [];
  let carry: XNode[] = [];
  for (const node of blocks) {
    if (!isEl(node)) {
      out.push(node);
      continue;
    }
    if (node.n === 'w:p') {
      const pPr = kid(node, 'w:pPr');
      const mark = kid(pPr, 'w:rPr');
      const gone = kids(mark).some((k) => (accept ? k.n === 'w:del' || k.n === 'w:moveFrom' : k.n === 'w:ins' || k.n === 'w:moveTo'));
      const content = node.k.filter((k) => k !== pPr).flatMap((k) => settle(k, accept));
      let props = pPr && settleProps(pPr, accept);
      const own = kid(props, 'w:rPr');
      if (own) {
        const next = settleProps({ ...own, k: own.k.filter((k) => !(isEl(k) && /^w:(ins|del|moveFrom|moveTo)$/.test(k.n))) }, accept);
        props = setProp(props!, P_ORDER, 'w:rPr', next ?? null);
        if (!props.k.length) props = undefined;
      }
      if (kid(props, 'w:sectPr') && findEl(kid(props, 'w:sectPr')!, (e) => TRACK_RE.test(e.n))) throw blocked('This document has a tracked change of the page settings. Use Word for it.');
      const k = [...(props ? [props] : []), ...carry, ...content];
      const next = k.length === node.k.length && k.every((x, i) => x === node.k[i]) ? node : withKids(node, k);
      if (gone && !kid(props, 'w:sectPr')) {
        carry = [...carry, ...content]; // the text goes on in the next paragraph, with the format of that one
        out.push({ ...node, n: '\0' });
        continue;
      }
      if (!carry.length) check(node, next);
      carry = [];
      out.push(next);
      continue;
    }
    // (a table that goes away completely does not stop the text before it)
    if (node.n === 'w:tbl' && kids(node, 'w:tr').length && kids(node).every((r) => !/^w:(sdt|customXml)$/.test(r.n) && (r.n !== 'w:tr' || kids(kid(r, 'w:trPr')).some((x) => x.n === (accept ? 'w:del' : 'w:ins'))))) {
      (carry.some(isEl) ? carry : out).push(...halfMarks(node)); // (a mark that starts in the text before stays before its end)
      continue;
    }
    if (carry.some((k) => isEl(k)) && node.n !== 'w:sectPr' && !MARKS.has(node.n)) throw blocked('A removed paragraph mark stands before a table or another special block. Accept or reject the changes in Word.');
    if (node.n === 'w:tbl') {
      const k = node.k.flatMap((r): XNode[] => {
        if (!isEl(r)) return [r];
        if (r.n !== 'w:tr') {
          if (findEl({ ...r, k: [r] }, (e) => TRACK_RE.test(e.n))) throw blocked('This document has tracked changes of a table format. Use Word for them.');
          return [r];
        }
        const trPr = kid(r, 'w:trPr');
        if (kids(trPr).some((x) => x.n === (accept ? 'w:del' : 'w:ins'))) return halfMarks(r);
        if (kids(trPr).some((x) => x.n === 'w:trPrChange') || kid(kid(r, 'w:tblPrEx'), 'w:tblPrExChange')) throw blocked('This document has tracked changes of a table format. Use Word for them.');
        const rk = r.k.map((x) => {
          if (x === trPr && trPr) {
            const left = trPr.k.filter((y) => !(isEl(y) && (y.n === 'w:ins' || y.n === 'w:del')));
            return left.length === trPr.k.length ? trPr : withKids(trPr, left);
          }
          if (!isEl(x) || x.n !== 'w:tc') return x;
          if (kids(kid(x, 'w:tcPr')).some((y) => TRACK_RE.test(y.n))) throw blocked('This document has tracked changes of table cells. Use Word for them.');
          const ck = settleBlocks(x.k, accept, check);
          if (!ck.some((y) => isEl(y) && y.n === 'w:p')) ck.push(mk('w:p'));
          return ck.length === x.k.length && ck.every((y, i) => y === x.k[i]) ? x : withKids(x, ck);
        });
        return [rk.every((x, i) => x === r.k[i]) ? r : withKids(r, rk)];
      });
      if (!k.some((r) => isEl(r) && r.n === 'w:tr')) continue;
      out.push(k.length === node.k.length && k.every((x, i) => x === node.k[i]) ? node : withKids(node, k));
      continue;
    }
    if (TRACK_RE.test(node.n)) throw blocked('This document has a kind of tracked change that FileStudio cannot accept or reject. Use Word for it.');
    if (/^w:move(From|To)Range(Start|End)$/.test(node.n)) continue;
    (carry.some(isEl) && MARKS.has(node.n) ? carry : out).push(node);
  }
  // Text left over at the end stays in the last removed paragraph.
  const last = out.map((n) => isEl(n) && n.n === '\0').lastIndexOf(true);
  if (carry.some((k) => isEl(k))) {
    const el = out[last] as XEl;
    out[last] = withKids({ ...el, n: 'w:p' }, carry);
  }
  return out.filter((n) => !(isEl(n) && n.n === '\0'));
}

// ----- checks of an op -----

const isObj = (v: unknown): v is Record<string, unknown> => typeof v === 'object' && v !== null && !Array.isArray(v) && !(v instanceof Uint8Array);

function readPos(v: unknown): DocxPos {
  if (!isObj(v) || !Number.isSafeInteger(v.p) || !Number.isSafeInteger(v.o) || (v.o as number) < 0) throw invalid();
  return { p: v.p as number, o: v.o as number };
}

function readFind(v: Record<string, unknown>): { find: string; matchCase: boolean; wholeWord: boolean } {
  if (typeof v.find !== 'string' || !v.find || v.find.length > 1000 || v.find.includes('\ufffc')) throw invalid('Type the text to find (at most 1,000 characters).');
  return { find: v.find, matchCase: v.matchCase === true, wholeWord: v.wholeWord === true };
}

function cleanText(v: unknown, max = Infinity): string {
  if (typeof v !== 'string' || v.length > max) throw invalid();
  return v.replace(/\r\n?|\u2029/g, '\n').replace(/\u2028/g, '\v').replace(XML_BAD_CHARS_RE, '').replace(/\ufffc/g, '');
}

function numberIn(v: unknown, min: number, max: number): number {
  if (typeof v !== 'number' || !(v >= min && v <= max)) throw invalid(`This value must be between ${min} and ${max}.`);
  return v;
}

function oneOf<T extends string>(v: unknown, list: readonly T[]): T {
  if (!list.includes(v as T)) throw invalid();
  return v as T;
}

function readFormat(v: unknown): DocxFormat {
  if (!isObj(v)) throw invalid();
  const out: DocxFormat = {};
  for (const key of ['bold', 'italic', 'underline', 'strike'] as const) {
    if (v[key] === undefined) continue;
    if (typeof v[key] !== 'boolean') throw invalid();
    out[key] = v[key];
  }
  if (v.color !== undefined) {
    if (v.color !== null && !(typeof v.color === 'string' && /^#?[0-9a-f]{6}$/i.test(v.color))) throw invalid();
    out.color = v.color === null ? null : v.color.replace('#', '').toUpperCase();
  }
  if (v.highlight !== undefined) out.highlight = v.highlight === null ? null : oneOf(v.highlight, Object.keys(HIGHLIGHTS));
  if (v.size !== undefined) out.size = v.size === null ? null : numberIn(v.size, 1, 1638);
  if (v.font !== undefined) {
    if (v.font !== null && !(typeof v.font === 'string' && /^[^\x00-\x1f;<>"]{1,64}$/.test(v.font.trim()))) throw invalid('This is not a font name.');
    out.font = v.font === null ? null : v.font.trim();
  }
  if (v.vert !== undefined) out.vert = v.vert === null ? null : oneOf(v.vert, ['super', 'sub'] as const);
  return out;
}

function readPaste(v: unknown): DocxPasteBlock[] {
  const list = <T>(x: unknown, max: number, read: (item: Record<string, unknown>) => T): T[] => {
    if (!Array.isArray(x) || x.length > max) throw invalid('This text is too large. Paste it in smaller pieces.');
    return x.map((item) => read(isObj(item) ? item : {}));
  };
  const para = (b: Record<string, unknown>): DocxPastePara => ({
    runs: list(b.runs, 10_000, (r) => ({ text: cleanText(r.text).replace(/\n/g, '\v'), ...(r.format === undefined ? {} : { format: readFormat(r.format) }), ...(r.url === undefined ? {} : { url: readUrl(r.url) ?? undefined }) })),
    ...(b.style === undefined ? {} : { style: oneOf(b.style, Object.keys(STYLE_KEYS)) }),
    ...(b.align === undefined ? {} : { align: oneOf(b.align, ['left', 'center', 'right', 'justify'] as const) }),
    ...(isObj(b.list) ? { list: { kind: oneOf(b.list.kind, ['bullet', 'number'] as const), level: whole(b.list.level, 0, 8), ...(b.list.first === true ? { first: true as const } : {}) } } : {}),
  });
  const cell = (c: Record<string, unknown>): DocxPasteCell => ({
    paras: list(c.paras, 10_000, para),
    ...(c.cols === undefined ? {} : { cols: whole(c.cols, 1, 63) }),
    ...(c.rows === undefined ? {} : { rows: whole(c.rows, 1, 500) }),
  });
  const blocks = list(v, MAX_NEW_PARAS, (b): DocxPasteBlock => (b.rows === undefined ? para(b) : { rows: list(b.rows, 500, (r) => ({ cells: list(r.cells, 63, cell) })) }));
  if (!blocks.length || blocks.some((b) => 'rows' in b && !b.rows.some((r) => r.cells.length))) throw invalid();
  return blocks;
}

function whole(v: unknown, min: number, max: number): number {
  const n = numberIn(v, min, max);
  if (!Number.isInteger(n)) throw invalid();
  return n;
}

function readParas(v: unknown): number[] {
  if (!Array.isArray(v) || !v.length || v.length > 100_000 || !v.every((n) => Number.isSafeInteger(n))) throw invalid();
  return v as number[];
}

function readUrl(v: unknown): string | null {
  if (v === null) return null;
  const url = typeof v === 'string' ? v.trim() : '';
  if (/^#[^#\x00-\x20][^\x00-\x1f]{0,1998}$/.test(url)) return cleanText(url); // (other programs allow any letter in the name of a bookmark)
  if (url.length > 2000 || /[\x00-\x20"<>\\^`{|}]/.test(url) || !/^(https?:\/\/[^/]|mailto:[^@]+@|tel:\+?\d|ftp:\/\/[^/]|#[^#])/i.test(url)) {
    throw invalid('This link is not possible. Use an address that starts with https://, http://, mailto:, tel: or ftp://, or # and the name of a bookmark.');
  }
  return url;
}

function readColor(v: unknown): string | null {
  if (v !== null && !(typeof v === 'string' && /^#?[0-9a-f]{6}$/i.test(v))) throw invalid();
  return v === null ? null : v.replace('#', '').toUpperCase();
}

const BOOKMARK_RE = /^(?=.{1,40}$)\p{L}[\p{L}\p{M}\p{N}_]*$/u;

function parseDocxOp(raw: Record<string, unknown>): DocxOp {
  const flag = (key: string): object => (raw[key] === true ? { [key]: true } : {});
  const size = (): { width?: number; height?: number } => ({
    ...(raw.width === undefined ? {} : { width: numberIn(raw.width, 1, 1584) }),
    ...(raw.height === undefined ? {} : { height: numberIn(raw.height, 1, 1584) }),
  });
  const alt = (): { alt?: string } => (raw.alt === undefined ? {} : { alt: cleanText(raw.alt, 2000).replace(/[\n\v]/g, ' ') });
  switch (raw.kind) {
    case 'text':
      return { kind: 'text', from: readPos(raw.from), to: readPos(raw.to), text: cleanText(raw.text), ...(raw.format === undefined ? {} : { format: readFormat(raw.format) }) };
    case 'format': {
      if (raw.clear === true) return { kind: 'format', from: readPos(raw.from), to: readPos(raw.to), clear: true };
      return { kind: 'format', from: readPos(raw.from), to: readPos(raw.to), set: readFormat(raw.set) };
    }
    case 'para': {
      if (!isObj(raw.set)) throw invalid();
      const s = raw.set;
      const set: DocxParaFormat = {};
      if (s.style !== undefined) {
        if (typeof s.style !== 'string' || !s.style || s.style.length > 255) throw invalid();
        set.style = s.style;
      }
      if (s.align !== undefined) set.align = s.align === null ? null : oneOf(s.align, ['left', 'center', 'right', 'justify'] as const);
      if (s.indentBy !== undefined) {
        if (s.indentBy !== 1 && s.indentBy !== -1) throw invalid();
        set.indentBy = s.indentBy;
      }
      const ranges: [keyof DocxParaFormat & ('indentLeft' | 'indentRight' | 'indentFirst' | 'before' | 'after' | 'line'), number, number][] = [
        ['indentLeft', 0, 1584], ['indentRight', 0, 1584], ['indentFirst', -1584, 1584], ['before', 0, 1584], ['after', 0, 1584], ['line', 0.06, 132],
      ];
      for (const [key, min, max] of ranges) if (s[key] !== undefined) set[key] = s[key] === null ? null : numberIn(s[key], min, max);
      return { kind: 'para', ps: readParas(raw.ps), set };
    }
    case 'list':
      return { kind: 'list', ps: readParas(raw.ps), list: oneOf(raw.list, ['bullet', 'number', 'none'] as const), ...(raw.start === undefined ? {} : { start: oneOf(raw.start, ['new', 'continue'] as const) }) };
    case 'replaceAll':
      return { kind: 'replaceAll', ...readFind(raw), replace: cleanText(raw.replace, 10_000).replace(/\n/g, '\v') };
    case 'tableInsert':
      return { kind: 'tableInsert', at: readPos(raw.at), rows: Math.trunc(numberIn(raw.rows, 1, 500)), cols: Math.trunc(numberIn(raw.cols, 1, 63)) };
    case 'tableEdit':
      if (!Number.isSafeInteger(raw.cell)) throw invalid();
      return { kind: 'tableEdit', cell: raw.cell as number, what: oneOf(raw.what, ['rowBefore', 'rowAfter', 'rowDelete', 'colBefore', 'colAfter', 'colDelete', 'tableDelete'] as const) };
    case 'cellMerge':
      return { kind: 'cellMerge', from: readPos(raw.from), to: readPos(raw.to) };
    case 'cellSplit':
      return { kind: 'cellSplit', from: readPos(raw.from), to: readPos(raw.to), rows: Math.trunc(numberIn(raw.rows, 1, 100)), cols: Math.trunc(numberIn(raw.cols, 1, 63)) };
    case 'cellShade':
      return { kind: 'cellShade', from: readPos(raw.from), to: readPos(raw.to), fill: readColor(raw.fill) };
    case 'cellBorders': {
      if (raw.line !== null && !isObj(raw.line)) throw invalid();
      const line = raw.line && { size: numberIn(raw.line.size, 0.25, 12), color: readColor(raw.line.color) };
      return { kind: 'cellBorders', from: readPos(raw.from), to: readPos(raw.to), sides: oneOf(raw.sides, ['all', 'outside', 'inside', 'top', 'bottom', 'left', 'right'] as const), line };
    }
    case 'formatPaste':
      if (!Number.isSafeInteger(raw.brush)) throw invalid();
      return { kind: 'formatPaste', from: readPos(raw.from), to: readPos(raw.to), brush: raw.brush as number, ...(raw.click === true ? { click: true as const } : {}) };
    case 'case':
      return { kind: 'case', from: readPos(raw.from), to: readPos(raw.to), mode: oneOf(raw.mode, ['upper', 'lower', 'sentence', 'title', 'toggle'] as const) };
    case 'commentAdd':
    case 'commentReply':
    case 'commentSet': {
      const text = cleanText(raw.text, 100_000).trim();
      if (!text) throw invalid('Type the text of the comment.');
      if (raw.kind === 'commentSet') return { kind: 'commentSet', id: cleanText(raw.id, 20), text };
      const author = cleanText(raw.author, 255).replace(/\s+/g, ' ').trim() || 'Author';
      if (raw.kind === 'commentReply') return { kind: 'commentReply', id: cleanText(raw.id, 20), text, author };
      return { kind: 'commentAdd', from: readPos(raw.from), to: readPos(raw.to), text, author };
    }
    case 'paste':
      return { kind: 'paste', from: readPos(raw.from), to: readPos(raw.to), blocks: readPaste(raw.blocks) };
    case 'noteAdd':
    case 'noteSet': {
      const text = cleanText(raw.text, 100_000).trim();
      if (!text) throw invalid('Type the text of the note.');
      if (raw.kind === 'noteSet') return { kind: 'noteSet', id: cleanText(raw.id, 30), text };
      return { kind: 'noteAdd', at: readPos(raw.at), note: oneOf(raw.note, ['footnote', 'endnote'] as const), text };
    }
    case 'fieldInsert':
      return { kind: 'fieldInsert', at: readPos(raw.at), field: oneOf(raw.field, ['page', 'pages', 'date'] as const) };
    case 'fieldDelete':
      return { kind: 'fieldDelete', at: readPos(raw.at) };
    case 'contents':
      return { kind: 'contents', what: oneOf(raw.what, ['insert', 'update', 'delete'] as const), at: readPos(raw.at) };
    case 'noteDelete':
      return { kind: 'noteDelete', id: cleanText(raw.id, 30) };
    case 'commentDone':
      if (typeof raw.done !== 'boolean') throw invalid();
      return { kind: 'commentDone', id: cleanText(raw.id, 20), done: raw.done };
    case 'commentDelete':
      return { kind: 'commentDelete', id: cleanText(raw.id, 20) };
    case 'pictureInsert':
      if (!(raw.data instanceof Uint8Array) || !raw.data.length) throw invalid();
      return { kind: 'pictureInsert', at: readPos(raw.at), data: raw.data, ...alt(), ...size() };
    case 'pictureSet':
      if (raw.data !== undefined && !(raw.data instanceof Uint8Array)) throw invalid();
      return { kind: 'pictureSet', at: readPos(raw.at), ...(raw.data === undefined ? {} : { data: raw.data }), ...alt(), ...size() };
    case 'picturePaste':
      if (!Number.isSafeInteger(raw.clip)) throw invalid();
      return { kind: 'picturePaste', at: readPos(raw.at), clip: raw.clip as number };
    case 'pictureDelete':
    case 'pageBreak':
    case 'line':
      return { kind: raw.kind, at: readPos(raw.at) };
    case 'link':
      return { kind: 'link', from: readPos(raw.from), to: readPos(raw.to), ...(raw.heading === undefined ? { url: readUrl(raw.url) } : { url: '#', heading: whole(raw.heading, 0, Number.MAX_SAFE_INTEGER) }), ...(raw.text === undefined ? {} : { text: cleanText(raw.text, 10_000).replace(/[\n\v]/g, ' ') }) };
    case 'bookmarkAdd': {
      const name = cleanText(raw.name, 1000);
      if (!BOOKMARK_RE.test(name)) throw invalid('A bookmark name starts with a letter and has letters, numbers and _ only, at most 40.');
      return { kind: 'bookmarkAdd', from: readPos(raw.from), to: readPos(raw.to), name };
    }
    case 'bookmarkDelete':
      return { kind: 'bookmarkDelete', name: cleanText(raw.name, 1000) };
    case 'pageSetup': {
      const s = raw.set;
      if (!isObj(s) || typeof raw.all !== 'boolean') throw invalid();
      const set: DocxPageSet = {};
      if (s.size !== undefined) {
        if (!Array.isArray(s.size) || s.size.length !== 2) throw invalid();
        set.size = [numberIn(s.size[0], 28, 1584), numberIn(s.size[1], 28, 1584)];
      }
      if (s.landscape !== undefined) {
        if (typeof s.landscape !== 'boolean') throw invalid();
        set.landscape = s.landscape;
      }
      for (const side of ['top', 'right', 'bottom', 'left'] as const) if (s[side] !== undefined) set[side] = numberIn(s[side], 0, 1584);
      return { kind: 'pageSetup', at: readPos(raw.at), all: raw.all, set };
    }
    case 'headerAdd':
      return { kind: 'headerAdd', which: oneOf(raw.which, ['header', 'footer'] as const) };
    case 'track':
      if (typeof raw.on !== 'boolean') throw invalid();
      return { kind: 'track', on: raw.on };
    case 'revision':
      return { kind: 'revision', what: oneOf(raw.what, ['accept', 'reject'] as const), ...(raw.at === undefined ? {} : { at: readPos(raw.at) }) };
    default:
      throw invalid();
  }
}

/** Opens a .docx for editing (EngineLoader of the host). Throws EngineRefusal('blocked') for a file that must stay view-only. */
export async function openDocxEngine(base: Uint8Array, _context?: EngineContext): Promise<EditEngine<DocxOp, DocxChange>> {
  return DocxEngine.open(base);
}
