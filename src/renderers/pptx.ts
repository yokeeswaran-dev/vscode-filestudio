// .pptx -> slide model for the read-only presentation view (pptxtojson, normalised).
//
// The extension host parses the deck once; the webview gets the outline (PptxDeckMeta) at init and asks for slides
// one at a time (getSlide), so big decks with many images stay fast. Units are POINTS (1/72 inch) as pptxtojson
// reports them; the webview scales the slide to the available space.
//
// Pure module (no `vscode` import). pptxtojson draws the slides; what it does not report (deck order, hidden slides,
// titles, plain-text notes, fonts, content it drops) is read straight from the package with jszip. Failures throw an
// Error with a user-facing message (the library's error is kept as `cause`), like docx.ts.

// ===== IMPORTS =====

import { randomUUID } from 'node:crypto';
import { userInfo } from 'node:os';
import JSZip from 'jszip';
import { SaxesParser } from 'saxes';
import type {
  BaseElement as PjBaseElement,
  Element as PjElement,
  Fill as PjFill,
  Image as PjImage,
  Math as PjMath,
  Shape as PjShape,
  Text as PjText,
} from 'pptxtojson';
// Not the bare 'pptxtojson': its `main` is a UMD build, and as the package is "type": "module" esbuild bundles that
// file as ESM, where the UMD wrapper finds no `module`/`exports` and puts the API on globalThis — `parse` is then
// undefined in dist/extension.js. The ESM build (jszip and txml bundled inside) works; its types are dist/index.d.ts.
import { parse as parseDeck } from 'pptxtojson/dist/index.js';
import { EngineRefusal, type EditEngine, type EngineBuild, type EngineContext, type EngineSnapshot, type EngineStep } from './engine';
import { parseZip, readEntry, writeZip, type ZipPackage } from './sheet';

// ===== TYPES (shared with media/viewer.js — keep in sync) =====

/**
 * One drawable element of a slide. These are pptxtojson Element objects (see node_modules/pptxtojson/dist/index.d.ts)
 * after normalisation:
 *  - `layout: true` marks elements that come from the slide layout / master (drawn first, behind the slide's own);
 *  - video / audio elements are replaced by `PptxMediaPlaceholder` (media is never played or embedded);
 *  - images keep `base64` as a complete data: URI; `blob` fields are removed;
 *  - text / shape `content` is pptxtojson's HTML, NOT sanitised here — the webview sanitises it with DOMPurify;
 *    (0.1.2) it may hold `<br>`, tabs, styled spans and `<span class="pptx-bullet">` (bullet / number of a paragraph,
 *    lists are no longer `<ul>` / `<ol>`); text / shape elements may have `vert270: true` (vertical text read bottom
 *    to top, with `isVertical`); table cells may have `margin: { t, r, b, l }` (points);
 *  - groups keep their child elements (recursively normalised the same way).
 */
export type PptxElement = (PjElement | PptxMediaPlaceholder) & { layout?: boolean } & Partial<PictureLook>;

/** Look of a picture that pptxtojson drops. */
interface PictureLook {
  /** 0-1. */
  opacity: number;
  /** Points, as the shadow of a shape. */
  shadow: { h: number; v: number; blur: number; color: string };
}

export interface PptxMediaPlaceholder {
  type: 'media';
  mediaType: 'video' | 'audio';
  id: string;
  left: number;
  top: number;
  width: number;
  height: number;
  order: number;
}

export type PptxFill = PjFill;

/**
 * (0.1.2, additive) Chart settings read from the chart part, added to a `chart` element (pptxtojson reads only the
 * plot data). Series names and categories in `data` are decoded text; date categories are formatted.
 */
export interface PptxChartExtras {
  /** Chart title (missing: no title). */
  title?: string;
  /** Title text size in points. */
  titleSize?: number;
  /** Legend position (c:legendPos), or 'none' when the chart has no legend. */
  legend?: 'b' | 't' | 'l' | 'r' | 'tr' | 'none';
  /** Number format code (Excel) of the value axis / the secondary value axis; missing for General. */
  valueFormat?: string;
  valueFormat2?: string;
  /** Major gridlines on the value axis. */
  gridlines?: boolean;
  /** Text size in points (c:txPr of the chart or its axes). */
  fontSize?: number;
  /** Data labels per series (same order as `data`); null when the series shows none. */
  dataLabels?: Array<PptxDataLabels | null>;
  /** Combo charts: plot type of each series ('barChart', 'lineChart', 'areaChart', …) and its secondary-axis flag. */
  seriesTypes?: string[];
  secondary?: boolean[];
  /** Series names of a scatter chart (its `data` has none). */
  seriesNames?: string[];
}

export interface PptxDataLabels {
  value: boolean;
  percent: boolean;
  category: boolean;
  series: boolean;
  /** Number format code of the values (missing: the series' own format). */
  format?: string;
}

export interface PptxSlideInfo {
  /** 0-based position in the deck. */
  index: number;
  /** Title placeholder text ('' when the slide has no title). */
  title: string;
  /** Slide hidden in the presentation (<p:sld show="0">). Still shown in the viewer, marked as hidden. */
  hidden: boolean;
  hasNotes: boolean;
  /** Number of comments and answers, when there are some. */
  comments?: number;
  /**
   * (v0.2.0 integration, additive) Package part of the slide ('ppt/slides/slide3.xml'). A link to another slide names
   * this part ('slide3.xml'); the part number is not the deck position when slides were reordered. Missing when the
   * deck order could not be read (then the slides are in part-number order).
   */
  part?: string;
}

export interface PptxDeckMeta {
  /** Slide size in points. */
  width: number;
  height: number;
  slideCount: number;
  slides: PptxSlideInfo[];
  themeColors: string[];
  /** Fonts the deck uses (for a "font not installed" hint; never downloaded). */
  fonts: string[];
  /** Only when the presentation has sections. */
  sections?: PptxSection[];
  /** Content the viewer cannot show (video, audio, OLE objects, SmartArt without fallback, …), for the banner. */
  lossy: string[];
}

/** A comment on a slide. */
export interface PptxComment {
  /** Stable in the file ('0:3' or a GUID). */
  id: string;
  author: string;
  /** ISO date; without a zone it is the local time of the author. '' = not in the file. */
  date: string;
  text: string;
  /** Marked as resolved. */
  done?: true;
  /** Why its text cannot be changed here. */
  fixed?: string;
  /** Its mark on the slide (points); missing: the file does not say where it is (an answer, a comment of Microsoft 365). */
  at?: [number, number];
  replies: PptxComment[];
}

/** A section: the slides from `start` to the start of the next one (none: it is empty). */
export interface PptxSection {
  id: string;
  name: string;
  /** 0-based position in the deck. */
  start: number;
}

export interface PptxSlide {
  index: number;
  hidden: boolean;
  /** Slide background (resolved through layout / master), or null for white. */
  background: PptxFill | null;
  /** Layout/master elements first, then the slide's own, each group in pptxtojson `order`. */
  elements: PptxElement[];
  /** Speaker notes as plain text ('' when none). */
  notes: string;
  /** Missing: none. In the editor they come from the read {kind:'comments'}. */
  comments?: PptxComment[];
}

/** A parsed deck (renderPptx). A valid deck may have no slides (slideCount 0). */
export interface PptxDocument {
  meta: PptxDeckMeta;
  /** Slide `index` (0-based, deck order). Throws a RangeError for an index outside the deck. */
  getSlide(index: number): PptxSlide;
}

// ===== IMPLEMENTATION =====

/** Pictures as data: URIs (the webview CSP allows data: images); video and audio are never loaded. */
const PARSE_OPTIONS = {
  imageMode: 'base64',
  videoMode: 'none',
  audioMode: 'none',
  // PowerPoint's single line is 1.2 x the font size: a 200% line spacing is 2.4 x the font size.
  singleLineSpacingFactor: 1.2,
} as const;

type ParsedDeck = Awaited<ReturnType<typeof parseDeck>>;
type PjSlide = ParsedDeck['slides'][number];

// ===== LOSSY FEATURES =====

/** Banner names, in banner order. */
const LOSSY = {
  video: 'Video',
  audio: 'Audio',
  ole: 'Embedded objects (OLE)',
  controls: 'ActiveX controls',
  smartArt: 'SmartArt without a saved drawing',
  chartEx: 'Newer chart types (waterfall, treemap, …)',
  otherCharts: 'Radar / stock / surface / bubble charts (shown as data)',
  models3d: '3D models',
  ink: 'Ink drawings',
  linkedPictures: 'Linked pictures',
  pictures: 'Pictures a browser cannot show (EMF / WMF / TIFF)',
  missingPictures: 'Pictures missing from the file',
  damagedSlides: 'Damaged slides (shown empty)',
  macros: 'Macros (VBA project)',
  comments: 'Comments',
} as const;

const LOSSY_ORDER: string[] = Object.values(LOSSY);

/**
 * Markup (in a slide, layout or master) of content pptxtojson drops or the viewer does not play. pptxtojson skips OLE
 * objects, ActiveX controls, ink and every mc:AlternateContent other than equations and groups (3D models, chartex).
 */
const LOSSY_MARKUP: ReadonlyArray<readonly [RegExp, string]> = [
  [/<a:(?:videoFile|quickTimeFile)\b/, LOSSY.video],
  [/<a:(?:audioFile|wavAudioFile|audioCd)\b/, LOSSY.audio],
  [/<p:oleObj\b/, LOSSY.ole],
  [/<p:control\b/, LOSSY.controls],
  [/<p(?:14)?:contentPart\b/, LOSSY.ink],
  [/<\w+:model3d\b/i, LOSSY.models3d],
  [/\/drawing\/2014\/chartex"/, LOSSY.chartEx],
  // A picture linked to a file or URL and not stored in the package (never fetched).
  [/<a:blip\b(?=[^>]*\br:link=)(?![^>]*\br:embed=)/, LOSSY.linkedPictures],
];

/** A SmartArt frame; drawn only from the drawing PowerPoint saves with it (relationship type diagramDrawing). */
const DIAGRAM_FRAME_RE = /<a:graphicData\b[^>]*\buri="http:\/\/schemas\.openxmlformats\.org\/drawingml\/2006\/diagram"/;

/** Chart types the webview draws (3D variants flat); the others are shown as a labelled placeholder with the data. */
const DRAWN_CHART_TYPES = new Set([
  'barChart',
  'bar3DChart',
  'lineChart',
  'line3DChart',
  'areaChart',
  'area3DChart',
  'pieChart',
  'pie3DChart',
  'doughnutChart',
  'scatterChart',
]);

// ===== XML HELPERS =====

const XML_ENTITIES: Record<string, string> = { lt: '<', gt: '>', amp: '&', quot: '"', apos: "'" };

/**
 * XML character data -> text: entities and character references, then the OOXML `_xHHHH_` escapes Office writes for
 * control characters XML cannot hold (a vertical tab, i.e. a soft line break, is `_x000B_`).
 */
function decodeXml(text: string): string {
  if (!text.includes('&') && !text.includes('_x')) return text;
  return text
    .replace(/&(?:#(\d+)|#x([0-9a-fA-F]+)|([A-Za-z]+));/g, (all: string, dec?: string, hex?: string, name?: string) => {
      if (name) return XML_ENTITIES[name] ?? all;
      const code = dec !== undefined ? parseInt(dec, 10) : parseInt(hex ?? '', 16);
      return code > 0 && code <= 0x10ffff ? String.fromCodePoint(code) : all;
    })
    .replace(/_x(00[01][0-9A-Fa-f])_/g, (_all: string, hex: string) => {
      const code = parseInt(hex, 16);
      return code === 0x09 ? '\t' : code === 0x0a || code === 0x0b || code === 0x0d ? '\n' : '';
    });
}

/** Attributes of one start tag (`<a:off x="1" y="2"/>` -> { x: '1', y: '2' }), values decoded. */
function attrsOf(tag: string): Record<string, string> {
  const attrs: Record<string, string> = {};
  for (const m of tag.matchAll(/([\w.:-]+)\s*=\s*(?:"([^"]*)"|'([^']*)')/g)) attrs[m[1]] = decodeXml(m[2] ?? m[3] ?? '');
  return attrs;
}

/** Attributes of the first `<name …>` start tag in `xml` ({} when there is none). */
function firstTagAttrs(xml: string, name: string): Record<string, string> {
  const tag = new RegExp(`<${name}(?=[\\s/>])[^>]*>`).exec(xml);
  return tag ? attrsOf(tag[0]) : {};
}

/** Start and end tags (comments, processing instructions and CDATA are not matched). */
const TAG_RE = /<(\/?)([A-Za-z_][\w.:-]*)(?:[^>"']|"[^"]*"|'[^']*')*?(\/?)>/g;

/** The direct children of the first `<p:spTree>` (a slide, layout or master's shapes, in document order). */
function spTreeChildren(xml: string): Array<{ name: string; xml: string }> {
  const start = xml.search(/<p:spTree[\s>]/);
  if (start < 0) return [];
  const children: Array<{ name: string; xml: string }> = [];
  const re = new RegExp(TAG_RE.source, 'g');
  re.lastIndex = start;
  let depth = 0;
  let childStart = -1;
  let childName = '';
  for (let m = re.exec(xml); m; m = re.exec(xml)) {
    const [tag, closing, name, selfClosing] = m;
    if (closing) {
      depth--;
      if (depth === 1 && childStart >= 0) {
        children.push({ name: childName, xml: xml.slice(childStart, m.index + tag.length) });
        childStart = -1;
      }
      if (depth <= 0) break;
    } else if (selfClosing) {
      if (depth === 1) children.push({ name, xml: tag });
    } else {
      if (depth === 1) {
        childStart = m.index;
        childName = name;
      }
      depth++;
    }
  }
  return children;
}

/** Text of one `<a:p>` body: runs and fields, `<a:br/>` as a line break (paragraph properties skipped). */
function paragraphText(inner: string): string {
  const body = inner.replace(/<a:pPr\b[^>]*?(?:\/>|>[\s\S]*?<\/a:pPr>)/g, '');
  let text = '';
  for (const m of body.matchAll(/<a:t(?:\s[^>]*)?>([\s\S]*?)<\/a:t>|<a:br\b/g)) {
    text += m[1] !== undefined ? decodeXml(m[1]) : '\n';
  }
  return text;
}

/** Paragraph texts of a text body (or any markup holding `<a:p>` elements). */
function paragraphs(xml: string): string[] {
  return [...xml.matchAll(/<a:p\b[^>]*?(?:\/>|>([\s\S]*?)<\/a:p>)/g)].map((m) => paragraphText(m[1] ?? ''));
}

/** `<p:sp>` shapes whose placeholder type is one of `types` (`<p:sp>` never nests, so a lazy match is exact). */
function placeholderShapes(xml: string, types: ReadonlySet<string>): string[] {
  const shapes: string[] = [];
  for (const m of xml.matchAll(/<p:sp\b[^>]*>([\s\S]*?)<\/p:sp>/g)) {
    const type = firstTagAttrs(m[1], 'p:ph').type;
    if (type !== undefined && types.has(type)) shapes.push(m[1]);
  }
  return shapes;
}

const TITLE_TYPES: ReadonlySet<string> = new Set(['title', 'ctrTitle']);
const NOTES_BODY_TYPES: ReadonlySet<string> = new Set(['body']);

/** The slide title: text of the first title / centred-title placeholder, on one line. */
function slideTitle(xml: string): string {
  const shape = placeholderShapes(xml, TITLE_TYPES)[0];
  return shape ? paragraphs(shape).join(' ').replace(/\s+/g, ' ').trim() : '';
}

/** Speaker notes as plain text: the notes page's body placeholder, one line per paragraph. */
function notesText(xml: string): string {
  const lines = placeholderShapes(xml, NOTES_BODY_TYPES).flatMap((shape) => paragraphs(shape));
  return lines
    .join('\n')
    .replace(/[ \t]+$/gm, '')
    .replace(/^\n+|\n+$/g, '');
}

/** `<p:sld show="0">`: the slide is skipped in a slide show. */
function isHiddenSlide(xml: string): boolean {
  const show = firstTagAttrs(xml, 'p:sld').show;
  return show === '0' || show === 'false';
}

/** A slide part pptxtojson can read: a whole `<p:sld>` with its shape tree (not a missing, cut or non-XML part). */
function isReadableSlide(xml: string): boolean {
  return /<p:sld[\s>]/.test(xml) && /<p:spTree[\s>]/.test(xml) && /<\/p:sld>\s*$/.test(xml);
}

const EMU_PER_PT = 12700;

/** Position and size (points) of a frame or picture from its first `<p:xfrm>` / `<a:xfrm>`. */
function frameBox(xml: string): { left: number; top: number; width: number; height: number } | undefined {
  const xfrm = /<([pa]):xfrm\b[^>]*>([\s\S]*?)<\/\1:xfrm>/.exec(xml)?.[2];
  if (!xfrm) return undefined;
  const off = firstTagAttrs(xfrm, 'a:off');
  const ext = firstTagAttrs(xfrm, 'a:ext');
  const pt = (value: string | undefined): number => (Number(value) || 0) / EMU_PER_PT;
  return { left: pt(off.x), top: pt(off.y), width: pt(ext.cx), height: pt(ext.cy) };
}

// ===== PACKAGE =====

interface Relationship {
  id: string;
  /** Last segment of the relationship type URI ('slide', 'slideLayout', 'notesSlide', 'image', …). */
  type: string;
  /** Package path of the target part (or the raw target when external). */
  target: string;
  external: boolean;
}

const SLIDE_CONTENT_TYPE = 'application/vnd.openxmlformats-officedocument.presentationml.slide+xml';

/** Package path of `target` relative to the part `from` ('ppt/slides/slide1.xml' + '../media/a.png'). */
function resolvePart(from: string, target: string): string {
  let path = target.replace(/\\/g, '/');
  try {
    path = decodeURIComponent(path);
  } catch {
    // keep the raw target
  }
  const base = path.startsWith('/') ? '' : from.slice(0, from.lastIndexOf('/') + 1);
  const out: string[] = [];
  for (const segment of (base + path).split('/')) {
    if (segment === '..') out.pop();
    else if (segment !== '.' && segment !== '') out.push(segment);
  }
  return out.join('/');
}

/** Read access to the zip, tolerant of missing or damaged parts (pptxtojson reports those). */
class PptxPackage {
  readonly names: string[];
  private readonly texts = new Map<string, Promise<string | null>>();

  constructor(private readonly zip: JSZip) {
    this.names = Object.keys(zip.files).filter((name) => !zip.files[name].dir);
  }

  has(path: string): boolean {
    return this.zip.file(path) !== null;
  }

  /** A part as text (cached), or null when it is missing or cannot be inflated. */
  text(path: string): Promise<string | null> {
    let text = this.texts.get(path);
    if (!text) {
      const file = this.zip.file(path);
      text = file ? file.async('string').catch(() => null) : Promise.resolve(null);
      this.texts.set(path, text);
    }
    return text;
  }

  /** A binary part (a picture) as base64, or null when it is missing or cannot be inflated. */
  base64(path: string): Promise<string | null> {
    const file = this.zip.file(path);
    return file ? file.async('base64').catch(() => null) : Promise.resolve(null);
  }

  /** Relationships of a part (from `<dir>/_rels/<name>.rels`). */
  async rels(part: string): Promise<Relationship[]> {
    const slash = part.lastIndexOf('/');
    const xml = await this.text(`${part.slice(0, slash + 1)}_rels/${part.slice(slash + 1)}.rels`);
    if (!xml) return [];
    return [...xml.matchAll(/<Relationship\b[^>]*>/g)].map((m) => {
      const a = attrsOf(m[0]);
      const external = a.TargetMode === 'External';
      const target = a.Target ?? '';
      return {
        id: a.Id ?? '',
        type: (a.Type ?? '').replace(/^.*\//, ''),
        target: external ? target : resolvePart(part, target),
        external,
      };
    });
  }

  /** Target of the first internal relationship of `type`. */
  async relTarget(part: string, type: string): Promise<string | undefined> {
    return (await this.rels(part)).find((rel) => rel.type === type && !rel.external)?.target;
  }
}

// ===== OUTLINE (read from the package) =====

interface SlidePart {
  hidden: boolean;
  title: string;
  notes: string;
  /** The layout's own (non-placeholder) shapes, each as the ids pptxtojson may give its element. */
  layoutShapes: string[][];
  /** The layout sets showMasterSp="0": pptxtojson's layoutElements then hold only the layout's shapes. */
  masterShapesHidden: boolean;
  /** The slide part is missing or not readable XML (repairPackage gives pptxtojson an empty slide instead). */
  damaged?: boolean;
  /** Charts of the slide by the cNvPr id of their frame (read from the chart parts). */
  charts?: Map<string, ChartPartInfo>;
  /**
   * Links of shapes and pictures pptxtojson drops, by cNvPr id: a slide jump action ('ppaction://hlinkshowjump?…',
   * followed by the webview) or another slide's package part.
   */
  links?: Map<string, string>;
  /** Transparency and shadow of pictures, by cNvPr id. */
  pictureLooks?: Map<string, Partial<PictureLook>>;
  /** Frames pptxtojson draws nothing for (OLE objects, linked pictures), shown as a picture or a labelled box. */
  frames?: FramePlaceholder[];
  comments?: PptxComment[];
}

/** A frame pptxtojson skips, drawn as its preview picture or as a labelled box. Units are points. */
interface FramePlaceholder {
  id: string;
  label: string;
  left: number;
  top: number;
  width: number;
  height: number;
  /** Preview picture as a data: URI and its package path (checked like any picture). */
  picture?: { uri: string; ref: string };
}

interface LayoutInfo {
  shapes: string[][];
  masterShapesHidden: boolean;
}

interface DeckOutline {
  /** Per pptxtojson slide (its `slides` order); undefined for parts not in the deck. */
  parts: Array<SlidePart | undefined>;
  /** Deck order (presentation.xml sldIdLst) as indexes into pptxtojson's `slides`. */
  order: number[];
  /** Package part of each pptxtojson slide (its `slides` order). */
  names: string[];
  sections: PptxSection[];
  fonts: string[];
  lossy: Set<string>;
}

const NO_PART: SlidePart = { hidden: false, title: '', notes: '', layoutShapes: [], masterShapesHidden: false };

/** `<p:cNvPr …>…</p:cNvPr>` with children (a self-closing one has no link). */
const CNVPR_RE = /<p:cNvPr\b((?:[^>"']|"[^"]*"|'[^']*')*?)(?<!\/)>([\s\S]*?)<\/p:cNvPr>/g;

/**
 * Links of shapes and pictures that pptxtojson drops (it keeps only http(s) hyperlinks): slide jump actions (Next /
 * Previous / First / Last slide) and links to another slide of the deck, by cNvPr id.
 */
function shapeLinks(xml: string, rels: Relationship[]): Map<string, string> {
  const links = new Map<string, string>();
  for (const m of xml.matchAll(CNVPR_RE)) {
    const id = attrsOf(m[1]).id;
    const click = firstTagAttrs(m[2], 'a:hlinkClick');
    if (!id) continue;
    const action = click.action ?? '';
    const rel = click['r:id'] ? rels.find((r) => r.id === click['r:id']) : undefined;
    if (/^ppaction:\/\/hlinkshowjump\?jump=\w+/i.test(action)) links.set(id, action);
    else if (rel && (rel.external ? /^mailto:/i.test(rel.target) && !action : rel.type === 'slide')) links.set(id, rel.target);
  }
  return links;
}

/** Top-level nodes pptxtojson turns into elements. */
/** The transparency and the outer shadow (in a plain colour) of the pictures of a slide. */
function pictureLooks(xml: string): Map<string, Partial<PictureLook>> {
  const looks = new Map<string, Partial<PictureLook>>();
  if (!/<a:(?:alphaModFix|outerShdw)\b/.test(xml)) return looks;
  for (const [pic] of xml.matchAll(/<p:pic\b[^>]*>[\s\S]*?<\/p:pic>/g)) {
    const { id } = firstTagAttrs(pic, 'p:cNvPr');
    const amount = Number(firstTagAttrs(pic, 'a:alphaModFix').amt);
    const look: Partial<PictureLook> = {};
    if (amount >= 0 && amount < 100000) look.opacity = amount / 100000;
    const shadow = /<a:outerShdw\b[^>]*>[\s\S]*?<\/a:outerShdw>/.exec(pic)?.[0];
    const color = shadow && (/<a:prstClr\s+val="black"/.test(shadow) ? '000000' : /<a:srgbClr\s+val="([0-9A-Fa-f]{6})"/.exec(shadow)?.[1]);
    if (shadow && color) {
      const a = firstTagAttrs(shadow, 'a:outerShdw');
      const angle = ((Number(a.dir) || 0) / 60000 / 180) * Math.PI;
      const distance = (Number(a.dist) || 0) / EMU_PER_PT;
      const alpha = Number(firstTagAttrs(shadow, 'a:alpha').val ?? 100000) / 100000;
      look.shadow = { h: distance * Math.cos(angle), v: distance * Math.sin(angle), blur: (Number(a.blurRad) || 0) / EMU_PER_PT, color: `#${color}${Math.round(clamp01(alpha) * 255).toString(16).padStart(2, '0')}` };
    }
    if (id && Object.keys(look).length > 0) looks.set(id, look);
  }
  return looks;
}

const DRAWABLE_NODES = new Set(['p:sp', 'p:cxnSp', 'p:pic', 'p:graphicFrame', 'p:grpSp', 'mc:AlternateContent']);

/**
 * The shapes pptxtojson draws from a layout (its getLayoutElements: every top-level node but `<p:sp>` placeholders),
 * each as the cNvPr ids its element may get (an mc:AlternateContent takes its id from the Choice or the Fallback).
 */
function layoutShapeIds(xml: string): string[][] {
  const firstId = (markup: string): string | undefined => firstTagAttrs(markup, 'p:cNvPr').id;
  const shapes: string[][] = [];
  for (const child of spTreeChildren(xml)) {
    if (!DRAWABLE_NODES.has(child.name)) continue;
    if (child.name === 'p:sp' && /<p:ph[\s/>]/.test(/<p:nvSpPr[\s>][\s\S]*?<\/p:nvSpPr>/.exec(child.xml)?.[0] ?? '')) {
      continue;
    }
    const ids =
      child.name === 'mc:AlternateContent'
        ? [...child.xml.matchAll(/<mc:(?:Choice|Fallback)\b[^>]*>([\s\S]*?)<\/mc:(?:Choice|Fallback)>/g)].map((m) => firstId(m[1]))
        : [firstId(child.xml)];
    shapes.push(ids.filter((id): id is string => id !== undefined));
  }
  return shapes;
}

/** Slide parts in pptxtojson's order: [Content_Types] slide overrides sorted by the number in the part name. */
async function parsedSlideOrder(pkg: PptxPackage): Promise<string[]> {
  const xml = (await pkg.text('[Content_Types].xml')) ?? '';
  const parts: string[] = [];
  for (const m of xml.matchAll(/<Override\b[^>]*>/g)) {
    const a = attrsOf(m[0]);
    if (a.ContentType === SLIDE_CONTENT_TYPE && a.PartName) parts.push(a.PartName.slice(1));
  }
  const num = (part: string): number => Number(/(\d+)\.xml/.exec(part)?.[1] ?? 0);
  return parts.sort((a, b) => num(a) - num(b));
}

/** Slide parts in deck order (presentation.xml sldIdLst). */
async function deckSlideOrder(pkg: PptxPackage): Promise<string[]> {
  const xml = (await pkg.text('ppt/presentation.xml')) ?? '';
  const targets = new Map(
    (await pkg.rels('ppt/presentation.xml')).filter((rel) => rel.type === 'slide' && !rel.external).map((rel) => [rel.id, rel.target]),
  );
  const list = /<p:sldIdLst\b[\s\S]*?<\/p:sldIdLst>/.exec(xml)?.[0] ?? '';
  const order: string[] = [];
  for (const m of list.matchAll(/<p:sldId\b[^>]*>/g)) {
    const target = targets.get(attrsOf(m[0])['r:id'] ?? '');
    if (target) order.push(target);
  }
  return order;
}

class OutlineReader {
  readonly lossy = new Set<string>();
  /** Theme fonts (headings / body) first, then fonts set directly on text. */
  readonly themeFonts = new Set<string>();
  readonly fonts = new Set<string>();
  private readonly layouts = new Map<string, LayoutInfo>();
  private readonly masters = new Set<string>();
  private commentAuthors?: Promise<CommentAuthors>;

  constructor(private readonly pkg: PptxPackage) {}

  async read(): Promise<DeckOutline> {
    const parsedOrder = await parsedSlideOrder(this.pkg);
    const indexOf = new Map(parsedOrder.map((part, i) => [part.toLowerCase(), i]));
    const order: number[] = [];
    const seen = new Set<number>();
    for (const part of await deckSlideOrder(this.pkg)) {
      const i = indexOf.get(part.toLowerCase());
      if (i !== undefined && !seen.has(i)) {
        seen.add(i);
        order.push(i);
      }
    }
    // Without a usable sldIdLst, keep pptxtojson's order.
    if (order.length === 0) parsedOrder.forEach((_part, i) => order.push(i));

    const parts: Array<SlidePart | undefined> = parsedOrder.map(() => undefined);
    for (const i of order) parts[i] = await this.readSlide(parsedOrder[i]);

    if (this.pkg.names.some((name) => /^ppt\/vbaProject\.bin$/i.test(name))) this.lossy.add(LOSSY.macros);
    const sections = await this.readSections(order.map((i) => parsedOrder[i]));
    return { parts, order, names: parsedOrder, sections, fonts: [...new Set([...this.themeFonts, ...this.fonts])], lossy: this.lossy };
  }

  /** The sections of presentation.xml for the slides `shown`. */
  private async readSections(shown: readonly string[]): Promise<PptxSection[]> {
    const xml = (await this.pkg.text('ppt/presentation.xml')) ?? '';
    if (!/:sectionLst[\s>]/.test(xml)) return [];
    const targets = new Map((await this.pkg.rels('ppt/presentation.xml')).map((rel) => [rel.id, rel.target.toLowerCase()]));
    const ids = new Map([...xml.matchAll(/<p:sldId\b[^>]*>/g)].map((m) => attrsOf(m[0])).map((a) => [targets.get(a['r:id'] ?? ''), a.id ?? '']));
    try {
      return sectionsOf(xml, parseXmlTree(xml), shown.map((part) => ids.get(part.toLowerCase()) ?? ''));
    } catch {
      return []; // the slides are shown without them
    }
  }

  private async readSlide(path: string): Promise<SlidePart> {
    const xml = (await this.pkg.text(path)) ?? '';
    const rels = await this.pkg.rels(path);
    const target = (type: string): string | undefined => rels.find((rel) => rel.type === type && !rel.external)?.target;
    this.scan(xml);
    if (DIAGRAM_FRAME_RE.test(xml) && !rels.some((rel) => rel.type === 'diagramDrawing')) this.lossy.add(LOSSY.smartArt);

    const notesPath = target('notesSlide');
    const notesXml = notesPath ? await this.pkg.text(notesPath) : null;
    const layoutPath = target('slideLayout');
    const layout = layoutPath ? await this.readLayout(layoutPath) : { shapes: [], masterShapesHidden: false };
    const damaged = !isReadableSlide(xml);
    if (damaged) this.lossy.add(LOSSY.damagedSlides);
    return {
      hidden: isHiddenSlide(xml),
      title: slideTitle(xml),
      notes: notesXml ? notesText(notesXml) : '',
      layoutShapes: layout.shapes,
      masterShapesHidden: layout.masterShapesHidden,
      damaged,
      charts: await this.readCharts(xml, rels),
      links: shapeLinks(xml, rels),
      pictureLooks: pictureLooks(xml),
      frames: await this.readFrames(xml, rels),
      comments: await this.readComments(rels),
    };
  }

  private async readComments(rels: Relationship[]): Promise<PptxComment[]> {
    const out: PptxComment[] = [];
    for (const rel of rels) {
      if (rel.type !== 'comments' || rel.external) continue;
      this.commentAuthors ??= (async () => {
        const parts = (await this.pkg.rels('ppt/presentation.xml')).filter((r) => AUTHOR_RELS.includes(r.type) && !r.external);
        return readAuthors(await Promise.all(parts.map(async (r) => (await this.pkg.text(r.target)) ?? '')));
      })();
      const found = readComments((await this.pkg.text(rel.target)) ?? '', await this.commentAuthors);
      if (found) out.push(...found.list);
      else this.lossy.add(LOSSY.comments);
    }
    return out;
  }

  /** The slide's charts (frames anywhere on the slide, groups included) by frame id. */
  private async readCharts(xml: string, rels: Relationship[]): Promise<Map<string, ChartPartInfo>> {
    const charts = new Map<string, ChartPartInfo>();
    for (const m of xml.matchAll(/<p:graphicFrame\b[\s\S]*?<\/p:graphicFrame>/g)) {
      const rid = firstTagAttrs(m[0], 'c:chart')['r:id'];
      const id = firstTagAttrs(m[0], 'p:cNvPr').id;
      const part = rid ? rels.find((rel) => rel.id === rid && !rel.external)?.target : undefined;
      const chartXml = part ? await this.pkg.text(part) : null;
      if (id && chartXml) charts.set(id, readChartPart(chartXml));
    }
    return charts;
  }

  /** Top-level OLE objects, linked pictures and SmartArt without a drawing (pptxtojson draws nothing for them). */
  private async readFrames(xml: string, rels: Relationship[]): Promise<FramePlaceholder[]> {
    const frames: FramePlaceholder[] = [];
    const noDrawing = !rels.some((rel) => rel.type === 'diagramDrawing');
    for (const child of spTreeChildren(xml)) {
      const ole = /presentationml\/2006\/ole"/.test(child.xml);
      const linked = child.name === 'p:pic' && /<a:blip\b(?=[^>]*\br:link=)(?![^>]*\br:embed=)/.test(child.xml);
      const smartArt = noDrawing && child.name === 'p:graphicFrame' && DIAGRAM_FRAME_RE.test(child.xml);
      if (!ole && !linked && !smartArt) continue;
      const box = frameBox(child.xml);
      const id = firstTagAttrs(child.xml, 'p:cNvPr').id ?? '';
      if (!box) continue;
      if (linked || smartArt) {
        frames.push({ id, label: linked ? 'Linked picture not loaded' : 'SmartArt not shown', ...box });
        continue;
      }
      const app = /^(Excel|Word|PowerPoint|Visio|Acrobat)/i.exec(firstTagAttrs(child.xml, 'p:oleObj').progId ?? '')?.[1];
      const frame: FramePlaceholder = { id, label: app ? `Embedded ${app} object not shown` : 'Embedded object not shown', ...box };
      // The preview picture Office saves with the object (often EMF, which a browser cannot draw).
      const rid = firstTagAttrs(child.xml, 'a:blip')['r:embed'];
      const ref = rid ? rels.find((rel) => rel.id === rid && !rel.external)?.target : undefined;
      const data = ref ? await this.pkg.base64(ref) : null;
      if (ref && data) frame.picture = { uri: `data:${mimeOfPart(ref)};base64,${data}`, ref };
      frames.push(frame);
    }
    return frames;
  }

  private async readLayout(path: string): Promise<LayoutInfo> {
    let info = this.layouts.get(path);
    if (!info) {
      const xml = (await this.pkg.text(path)) ?? '';
      this.scan(xml);
      const masterPath = await this.pkg.relTarget(path, 'slideMaster');
      if (masterPath) await this.readMaster(masterPath);
      // pptxtojson draws the master's shapes unless showMasterSp is exactly '0'.
      info = { shapes: layoutShapeIds(xml), masterShapesHidden: firstTagAttrs(xml, 'p:sldLayout').showMasterSp === '0' };
      this.layouts.set(path, info);
    }
    return info;
  }

  private async readMaster(path: string): Promise<void> {
    if (this.masters.has(path)) return;
    this.masters.add(path);
    this.scan((await this.pkg.text(path)) ?? '');
    const themePath = await this.pkg.relTarget(path, 'theme');
    const theme = themePath ? await this.pkg.text(themePath) : null;
    const fontScheme = theme ? /<a:fontScheme\b[\s\S]*?<\/a:fontScheme>/.exec(theme)?.[0] : undefined;
    if (fontScheme) collectFonts(fontScheme, this.themeFonts);
  }

  /** Lossy markup and fonts of a slide, layout or master. */
  private scan(xml: string): void {
    for (const [re, feature] of LOSSY_MARKUP) if (!this.lossy.has(feature) && re.test(xml)) this.lossy.add(feature);
    collectFonts(xml, this.fonts);
  }
}

/** Typefaces of `<a:latin>` / `<a:ea>` / `<a:cs>` (theme references such as `+mn-lt` and empty names skipped). */
function collectFonts(xml: string, into: Set<string>): void {
  for (const m of xml.matchAll(/<a:(?:latin|ea|cs)\b[^>]*>/g)) {
    const face = (attrsOf(m[0]).typeface ?? '').trim();
    if (face && !face.startsWith('+')) into.add(face);
  }
}

// ===== CHARTS (read from the chart part) =====

/** The part of ssf (SheetJS number formatter, untyped CommonJS) used for chart categories. */
interface SsfLib {
  format(fmt: string, value: number, opts?: { date1904?: boolean }): string;
  is_date(fmt: string): boolean;
}
// eslint-disable-next-line @typescript-eslint/no-require-imports
const SSF = require('ssf') as SsfLib;

/** Plot types drawn on a category axis: a chart mixing them (a combo chart) is drawn as one. */
const CATEGORY_PLOTS: ReadonlySet<string> = new Set(['barChart', 'bar3DChart', 'lineChart', 'line3DChart', 'areaChart', 'area3DChart']);

/** One series of a chart part, every plot group included (pptxtojson keeps only the last group). */
interface ChartSeriesPart {
  /** Plot group type ('barChart', 'lineChart', …). */
  plot: string;
  /** Plotted against the secondary value axis. */
  secondary: boolean;
  key: string;
  values: Array<{ x: string; y: number }>;
  xlabels: Record<string, string>;
  /** '#RRGGBB', or 'accent1'…'accent6' for a theme colour; '' when not set. */
  color: string;
  labels: PptxDataLabels | null;
}

interface ChartPartInfo {
  series: ChartSeriesPart[];
  /** Plot groups that have series (more than one: a combo chart). */
  plots: number;
  /** grouping / barDir of the first plot group. */
  grouping?: string;
  barDir?: string;
  extras: PptxChartExtras;
}

/** Inner markup of the first `<name>` element (lazy: for elements that do not nest), '' when there is none. */
function elementXml(xml: string, name: string): string {
  const m = new RegExp(`<${name}(?=[\\s/>])[^>]*?(?:/>|>([\\s\\S]*?)</${name}>)`).exec(xml);
  return m ? (m[1] ?? '') : '';
}

function hasElement(xml: string, name: string): boolean {
  return new RegExp(`<${name}(?=[\\s/>])`).test(xml);
}

/** `val` of the first `<name val="…"/>`. */
function valOf(xml: string, name: string): string | undefined {
  return firstTagAttrs(xml, name).val;
}

/** A boolean element (`<c:showVal val="1"/>`; a missing `val` is true). */
function flagOf(xml: string, name: string): boolean {
  if (!hasElement(xml, name)) return false;
  const val = valOf(xml, name);
  return val === undefined || val === '1' || val === 'true';
}

/** Cached points of a `c:strCache` / `c:numCache` / literal: text by idx, plus the cache's number format. */
function cachePoints(xml: string): { points: Map<string, string>; format?: string } {
  const points = new Map<string, string>();
  for (const m of xml.matchAll(/<c:pt\b([^>]*)>([\s\S]*?)<\/c:pt>/g)) {
    const idx = attrsOf(m[1]).idx;
    const v = /<c:v>([\s\S]*?)<\/c:v>/.exec(m[2]);
    if (idx !== undefined && v) points.set(idx, decodeXml(v[1]));
  }
  const format = /<c:formatCode>([\s\S]*?)<\/c:formatCode>/.exec(xml)?.[1];
  return { points, format: format === undefined ? undefined : decodeXml(format) };
}

/** A number format other than General (null / General: none). */
function realFormat(format: string | undefined): string | undefined {
  return format && format.trim() && format.trim().toLowerCase() !== 'general' ? format : undefined;
}

/** Categories with a number format (dates are stored as serial numbers) shown as the format shows them. */
function formatCategory(text: string, format: string | undefined, date1904: boolean): string {
  const value = Number(text);
  if (!format || text.trim() === '' || !Number.isFinite(value)) return text;
  try {
    return SSF.format(format, value, { date1904 });
  } catch {
    return text;
  }
}

/** Data labels of a `c:dLbls` (per-point `c:dLbl` overrides skipped); null when none is shown. */
function dataLabelsOf(xml: string, valueFormat: string | undefined): PptxDataLabels | null {
  const body = xml.replace(/<c:dLbl>[\s\S]*?<\/c:dLbl>/g, '');
  if (flagOf(body, 'c:delete')) return null;
  const labels: PptxDataLabels = {
    value: flagOf(body, 'c:showVal'),
    percent: flagOf(body, 'c:showPercent'),
    category: flagOf(body, 'c:showCatName'),
    series: flagOf(body, 'c:showSerName'),
  };
  if (!labels.value && !labels.percent && !labels.category && !labels.series) return null;
  const numFmt = firstTagAttrs(body, 'c:numFmt');
  const format = realFormat(numFmt.sourceLinked === '1' ? undefined : numFmt.formatCode) ?? valueFormat;
  if (format) labels.format = format;
  return labels;
}

/** Colour of a series (`c:spPr`: fill, or the line of a line series): '#RRGGBB' or a theme accent name. */
function seriesColor(serXml: string): string {
  const spPr = elementXml(serXml, 'c:spPr');
  const fill = elementXml(spPr, 'a:solidFill') || elementXml(elementXml(spPr, 'a:ln'), 'a:solidFill');
  const rgb = valOf(fill, 'a:srgbClr');
  if (rgb && /^[0-9a-f]{6}$/i.test(rgb)) return `#${rgb}`;
  const scheme = valOf(fill, 'a:schemeClr');
  return scheme && /^accent[1-6]$/.test(scheme) ? scheme : '';
}

/** Text size (points) of the first `a:defRPr sz` in `xml`. */
function textSize(xml: string): number | undefined {
  const sz = Number(firstTagAttrs(xml, 'a:defRPr').sz);
  return Number.isFinite(sz) && sz > 0 ? sz / 100 : undefined;
}

/**
 * What pptxtojson does not read from a chart part: every plot group (combo charts), decoded series names and
 * categories (dates formatted), title, legend, axis number formats, gridlines, text size and data labels.
 */
function readChartPart(xml: string): ChartPartInfo {
  const date1904 = flagOf(xml, 'c:date1904');
  const chart = elementXml(xml, 'c:chart');
  const plotArea = elementXml(chart, 'c:plotArea');
  const valAxes = [...plotArea.matchAll(/<c:valAx>([\s\S]*?)<\/c:valAx>/g)].map((m) => m[1]);
  const groups = [...plotArea.matchAll(/<c:(\w+Chart)>([\s\S]*?)<\/c:\1>/g)]
    .map((m) => ({ plot: m[1], xml: m[2], axes: [...m[2].matchAll(/<c:axId\b[^>]*>/g)].map((a) => attrsOf(a[0]).val ?? '') }))
    .filter((g) => /<c:ser>/.test(g.xml));
  const first = groups[0];
  const horizontal = first !== undefined && valOf(first.xml, 'c:barDir') === 'bar';
  /** The value axis of a plot group (scatter: its vertical one). */
  const valueAxisOf = (axes: string[]): string | undefined => {
    const own = valAxes.filter((ax) => axes.includes(valOf(ax, 'c:axId') ?? ''));
    const wanted = horizontal ? ['b', 't'] : ['l', 'r'];
    return own.find((ax) => wanted.includes(valOf(ax, 'c:axPos') ?? '')) ?? own[0];
  };

  const series: ChartSeriesPart[] = [];
  const seriesFormats: Array<string | undefined> = [];
  for (const group of groups) {
    const secondary = group !== first && group.axes.join() !== first.axes.join();
    const groupLabels = elementXml(group.xml.replace(/<c:ser>[\s\S]*?<\/c:ser>/g, ''), 'c:dLbls');
    for (const m of group.xml.matchAll(/<c:ser>([\s\S]*?)<\/c:ser>/g)) {
      const ser = m[1];
      const tx = elementXml(ser, 'c:tx');
      const name = cachePoints(tx).points.get('0') ?? decodeXml(/<c:v>([\s\S]*?)<\/c:v>/.exec(tx)?.[1] ?? '');
      const cat = cachePoints(elementXml(ser, 'c:cat') || elementXml(ser, 'c:xVal'));
      const val = cachePoints(elementXml(ser, 'c:val') || elementXml(ser, 'c:yVal'));
      const catFormat = realFormat(cat.format);
      const xlabels: Record<string, string> = {};
      for (const [idx, text] of cat.points) xlabels[idx] = formatCategory(text, catFormat, date1904);
      const valueFormat = realFormat(val.format);
      seriesFormats.push(valueFormat);
      const own = elementXml(ser, 'c:dLbls');
      series.push({
        plot: group.plot,
        secondary,
        key: name,
        values: [...val.points].map(([idx, text]) => ({ x: idx, y: parseFloat(text) })),
        xlabels,
        color: seriesColor(ser),
        labels: dataLabelsOf(hasElement(ser, 'c:dLbls') ? own : groupLabels, valueFormat),
      });
    }
  }

  const extras: PptxChartExtras = {};
  // The chart title (c:chart/c:title, before the plot area; axis titles are inside the axes).
  const head = chart.slice(0, Math.max(0, chart.search(/<c:plotArea[\s>]/)));
  if (hasElement(head, 'c:title') && !flagOf(head, 'c:autoTitleDeleted')) {
    const title = elementXml(head, 'c:title');
    const text = paragraphs(elementXml(title, 'c:tx')).join('\n').trim();
    // A title without text is PowerPoint's automatic one: the series name of a one-series chart.
    extras.title = text || (series.length === 1 && series[0].key ? series[0].key : 'Chart Title');
    const size = textSize(title);
    if (size) extras.titleSize = size;
  }
  const legend = elementXml(chart, 'c:legend');
  extras.legend = hasElement(chart, 'c:legend') ? ((valOf(legend, 'c:legendPos') ?? 'r') as PptxChartExtras['legend']) : 'none';
  /** Axis number format: its own, or (source-linked) the format of its first series. */
  const axisFormat = (ax: string | undefined, seriesFormat: string | undefined): string | undefined => {
    if (!ax) return undefined;
    const numFmt = firstTagAttrs(ax, 'c:numFmt');
    return numFmt.sourceLinked === '1' || !numFmt.formatCode ? seriesFormat : realFormat(numFmt.formatCode);
  };
  if (first) {
    const primary = valueAxisOf(first.axes);
    const format = axisFormat(primary, seriesFormats[0]);
    if (format) extras.valueFormat = format;
    extras.gridlines = primary ? hasElement(primary, 'c:majorGridlines') : true;
    const index2 = series.findIndex((s) => s.secondary);
    const second = index2 >= 0 ? groups.find((g) => g.plot === series[index2].plot && g !== first) : undefined;
    const format2 = second ? axisFormat(valueAxisOf(second.axes), seriesFormats[index2]) : undefined;
    if (format2) extras.valueFormat2 = format2;
  }
  // Text size: the chart's own text properties, else those of the legend / axes.
  const tail = xml.slice(xml.lastIndexOf('</c:chart>'));
  const size = textSize(elementXml(tail, 'c:txPr')) ?? textSize(plotArea.replace(/<c:\w+Chart>[\s\S]*?<\/c:\w+Chart>/g, '')) ?? textSize(legend);
  if (size) extras.fontSize = size;

  return {
    series,
    plots: groups.length,
    grouping: first ? valOf(first.xml, 'c:grouping') : undefined,
    barDir: first ? valOf(first.xml, 'c:barDir') : undefined,
    extras,
  };
}

// ===== PICTURES =====

/** Declared types a browser shows when the bytes match no known signature (pptxtojson names them by extension). */
const BROWSER_IMAGE_TYPES = new Set(['image/png', 'image/jpeg', 'image/gif', 'image/bmp', 'image/webp', 'image/avif']);

/** Declared picture type of a package part, by extension (like pptxtojson; checkPicture then reads the bytes). */
function mimeOfPart(path: string): string {
  const ext = (/\.([a-z0-9]+)$/i.exec(path)?.[1] ?? '').toLowerCase();
  if (ext === 'jpg' || ext === 'jpeg') return 'image/jpeg';
  if (ext === 'svg') return 'image/svg+xml';
  return ext ? `image/${ext}` : '';
}

/** Picture format by signature: a browser MIME type, or the name of a format a browser cannot show. */
function sniffPicture(head: Uint8Array): { mime: string } | { format: string } | undefined {
  const bytesAt = (offset: number, sig: number[]): boolean => sig.every((b, i) => head[offset + i] === b);
  const textAt = (offset: number, text: string): boolean => bytesAt(offset, [...text].map((c) => c.charCodeAt(0)));
  if (bytesAt(0, [0x89, 0x50, 0x4e, 0x47])) return { mime: 'image/png' };
  if (bytesAt(0, [0xff, 0xd8, 0xff])) return { mime: 'image/jpeg' };
  if (textAt(0, 'GIF8')) return { mime: 'image/gif' };
  if (textAt(0, 'RIFF') && textAt(8, 'WEBP')) return { mime: 'image/webp' };
  if (textAt(4, 'ftypavif') || textAt(4, 'ftypavis')) return { mime: 'image/avif' };
  if (bytesAt(0, [0x01, 0, 0, 0]) && textAt(40, ' EMF')) return { format: 'EMF' };
  if (bytesAt(0, [0xd7, 0xcd, 0xc6, 0x9a]) || bytesAt(0, [0x01, 0, 0x09, 0]) || bytesAt(0, [0x02, 0, 0x09, 0])) {
    return { format: 'WMF' };
  }
  if (bytesAt(0, [0x49, 0x49, 0x2a, 0]) || bytesAt(0, [0x4d, 0x4d, 0, 0x2a])) return { format: 'TIFF' };
  if (bytesAt(0, [0x1f, 0x8b])) return { format: 'compressed metafile' };
  if (textAt(0, 'BM')) return { mime: 'image/bmp' };
  if (bytesAt(0, [0, 0, 0x01, 0])) return { mime: 'image/x-icon' };
  return undefined;
}

type WebPicture = { uri: string } | { reason: string };

interface NormaliseContext {
  lossy: Set<string>;
  /** Checked pictures by package path: a picture on a master is checked (and rebuilt) once, not per slide. */
  pictures: Map<string, WebPicture>;
  /** Pictures missing from the package (repairPackage put an empty part in their place for pptxtojson). */
  missing: ReadonlySet<string>;
  /** Theme accent colours ('#RRGGBB', accent1 first). */
  themeColors: string[];
  /** The slide whose own elements are being normalised (undefined for layout and master elements). */
  part?: SlidePart;
}

/**
 * A picture pptxtojson loaded (`data:<type by extension>;base64,…`) as a data: URI the webview can show: the type is
 * taken from the bytes (pptxtojson leaves it empty for .bmp / .webp and trusts the extension), and formats a browser
 * cannot draw (EMF, WMF, TIFF) give the reason for a placeholder instead.
 */
function webPicture(uri: string, ref: string, ctx: NormaliseContext): WebPicture {
  const cached = ref ? ctx.pictures.get(ref) : undefined;
  if (cached) return cached;
  if (ref && ctx.missing.has(ref)) {
    ctx.lossy.add(LOSSY.missingPictures);
    return { reason: 'Picture missing from the file' };
  }
  const result = checkPicture(uri, ref, ctx.lossy);
  if (ref) ctx.pictures.set(ref, result);
  return result;
}

function checkPicture(uri: string, ref: string, lossy: Set<string>): WebPicture {
  const prefix = /^data:([^;,]*);base64,/.exec(uri ?? '');
  if (!prefix) return { reason: 'Picture not available' };
  const declared = prefix[1].toLowerCase();
  const head = Buffer.from(uri.slice(prefix[0].length, prefix[0].length + 64), 'base64');
  const kind = sniffPicture(head);
  let mime: string | undefined;
  if (kind && 'mime' in kind) mime = kind.mime;
  else if (!kind && declared === 'image/svg+xml' && /^﻿?\s*</.test(head.toString('utf8'))) mime = declared;
  else if (!kind && BROWSER_IMAGE_TYPES.has(declared)) mime = declared;
  if (mime) return { uri: mime === declared ? uri : `data:${mime};base64,${uri.slice(prefix[0].length)}` };

  lossy.add(LOSSY.pictures);
  const extension = /\.([a-z0-9]+)$/i.exec(ref)?.[1];
  const format = kind && 'format' in kind ? kind.format : extension ? extension.toUpperCase() : declared || 'unknown format';
  return { reason: `Picture not shown (${format})` };
}

function escapeXml(s: string): string {
  return s.replace(/[&<>"']/g, (c) => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&apos;' })[c] ?? c);
}

/** Grey dashed box with the reason, sized like the picture it replaces (e.g. "Picture not shown (EMF)"). */
function placeholderPicture(text: string, width: number, height: number): string {
  const w = Math.max(1, Math.round(Number.isFinite(width) && width > 0 ? width : 160));
  const h = Math.max(1, Math.round(Number.isFinite(height) && height > 0 ? height : 90));
  const size = Math.max(6, Math.min(14, w / 14, h / 3));
  const svg =
    `<svg xmlns="http://www.w3.org/2000/svg" width="${w}" height="${h}" viewBox="0 0 ${w} ${h}" preserveAspectRatio="none">` +
    `<rect x="0.5" y="0.5" width="${w - 1}" height="${h - 1}" fill="#8882" stroke="#888" stroke-dasharray="4 3"/>` +
    `<text x="${w / 2}" y="${h / 2}" font-family="sans-serif" font-size="${size.toFixed(1)}" fill="#888" ` +
    `text-anchor="middle" dominant-baseline="middle">${escapeXml(text)}</text>` +
    `</svg>`;
  return `data:image/svg+xml;base64,${Buffer.from(svg, 'utf8').toString('base64')}`;
}

// ===== NORMALISATION =====

/** Removes a field the webview must not get (pptxtojson `blob:` URLs only work in the page that created them). */
function dropKey(obj: object, key: string): void {
  delete (obj as Record<string, unknown>)[key];
}

/** pptxtojson lists nodes grouped by tag; `order` (document position) restores the drawing order. */
function byOrder<T extends { order?: unknown }>(elements: readonly T[]): T[] {
  const key = (el: T): number => {
    const n = Number(el.order);
    return Number.isFinite(n) ? n : Number.MAX_SAFE_INTEGER;
  };
  return [...elements].sort((a, b) => key(a) - key(b));
}

/** A shape / text fill: picture fills checked like pictures (a picture a browser cannot draw becomes a placeholder). */
function normaliseFill(fill: PjFill, width: number, height: number, ctx: NormaliseContext): PjFill {
  if (!fill || fill.type !== 'image' || !fill.value) return fill;
  const picture = webPicture(fill.value.base64, fill.value.ref, ctx);
  const value = { ...fill.value, base64: 'uri' in picture ? picture.uri : placeholderPicture(picture.reason, width, height) };
  dropKey(value, 'blob');
  return { ...fill, value };
}

/** The slide background, or null (white) when there is none or its picture cannot be shown. */
function normaliseBackground(fill: PjFill | undefined, ctx: NormaliseContext): PptxFill | null {
  if (!fill || !fill.value) return null;
  if (fill.type !== 'image') return fill;
  const picture = webPicture(fill.value.base64, fill.value.ref, ctx);
  if (!('uri' in picture)) return null;
  const value = { ...fill.value, base64: picture.uri };
  dropKey(value, 'blob');
  return { ...fill, value };
}

/**
 * A frame pptxtojson skips (OLE object, linked picture, SmartArt without drawing, damaged slide) as a picture: its
 * preview picture when a browser can show it, else a labelled placeholder box.
 */
function frameElement(frame: FramePlaceholder, order: number): PptxElement {
  const picture = frame.picture ? checkPicture(frame.picture.uri, frame.picture.ref, new Set()) : undefined;
  return {
    type: 'image',
    id: frame.id,
    name: frame.label,
    left: frame.left,
    top: frame.top,
    width: frame.width,
    height: frame.height,
    ref: frame.picture?.ref ?? '',
    base64: picture && 'uri' in picture ? picture.uri : placeholderPicture(frame.label, frame.width, frame.height),
    rotate: 0,
    isFlipH: false,
    isFlipV: false,
    order,
    geom: 'rect',
    borderColor: '',
    borderWidth: 0,
    borderType: 'solid',
    borderStrokeDasharray: '',
  } as Omit<PjImage, 'blob'> as PptxElement;
}

/**
 * A chart with what pptxtojson leaves out (PptxChartExtras): decoded names, formatted date categories and, for a combo
 * chart, the series of every plot group (pptxtojson keeps the last group only).
 */
function normaliseChart(el: Extract<PjElement, { type: 'chart' }>, ctx: NormaliseContext): PptxElement {
  if (!DRAWN_CHART_TYPES.has(el.chartType)) ctx.lossy.add(LOSSY.otherCharts);
  const info = ctx.part?.charts?.get(String(el.id ?? ''));
  if (!info) return el;
  const out: Record<string, unknown> = { ...el, ...info.extras };
  if (el.chartType === 'scatterChart' || el.chartType === 'bubbleChart') {
    out.seriesNames = info.series.map((s) => s.key);
    out.dataLabels = info.series.map((s) => s.labels);
    return out as unknown as PptxElement;
  }
  const combo = info.plots > 1 && CATEGORY_PLOTS.has(el.chartType) && info.series.every((s) => CATEGORY_PLOTS.has(s.plot));
  const series = combo ? info.series : info.series.filter((s) => s.plot === el.chartType);
  if (series.length === 0 || (!combo && series.length !== el.data.length)) return out as unknown as PptxElement;
  out.data = series.map((s) => ({ key: s.key, values: s.values, xlabels: s.xlabels }));
  out.dataLabels = series.map((s) => s.labels);
  if (combo) {
    const accent = (color: string): string => (/^accent([1-6])$/.exec(color) ? (ctx.themeColors[Number(color.slice(6)) - 1] ?? '') : color);
    out.chartType = series[0].plot;
    out.grouping = info.grouping;
    out.barDir = info.barDir;
    out.colors = series.map((s) => accent(s.color));
    out.seriesTypes = series.map((s) => s.plot);
    out.secondary = series.map((s) => s.secondary);
  }
  return out as unknown as PptxElement;
}

function normaliseElement(el: PjElement, ctx: NormaliseContext): PptxElement {
  const part = ctx.part;
  const id = String(el.id ?? '');
  const frame = part?.frames?.find((f) => f.id === id && id !== '');
  if (frame && part?.frames) {
    // pptxtojson's own element for the frame (an OLE object's fallback group) is replaced by the frame.
    part.frames = part.frames.filter((f) => f !== frame);
    return frameElement(frame, el.order);
  }
  const link = part?.links?.get(id);
  if (link && (el.type === 'shape' || el.type === 'text' || el.type === 'image') && !el.link) el = { ...el, link };
  switch (el.type) {
    case 'video':
    case 'audio': {
      ctx.lossy.add(el.type === 'video' ? LOSSY.video : LOSSY.audio);
      const { id, left, top, width, height, order } = el;
      return { type: 'media', mediaType: el.type, id: String(id ?? ''), left, top, width, height, order };
    }
    case 'image': {
      const picture = webPicture(el.base64, el.ref, ctx);
      const image: PjImage & Partial<PictureLook> = { ...el, ...part?.pictureLooks?.get(id), base64: 'uri' in picture ? picture.uri : placeholderPicture(picture.reason, el.width, el.height) };
      dropKey(image, 'blob');
      return image;
    }
    case 'math': {
      // An equation: LaTeX plus the picture PowerPoint saves for older readers.
      const picture = el.picBase64 ? webPicture(el.picBase64, el.picRef, ctx) : undefined;
      const math: PjMath = { ...el, picBase64: picture && 'uri' in picture ? picture.uri : '' };
      dropKey(math, 'picBlob');
      return math;
    }
    case 'shape':
    case 'text':
      return { ...el, fill: normaliseFill(el.fill, el.width, el.height, ctx) };
    case 'group':
      return { ...el, elements: normaliseElements(el.elements, ctx) as unknown as PjBaseElement[] };
    case 'diagram':
      return { ...el, elements: normaliseElements(el.elements, ctx) as unknown as Array<PjShape | PjText> };
    case 'chart':
      return normaliseChart(el, ctx);
    default:
      return el;
  }
}

function normaliseElements(elements: readonly PjElement[] | undefined, ctx: NormaliseContext, layout = false): PptxElement[] {
  return byOrder(elements ?? []).map((el) => {
    const out = normaliseElement(el, ctx);
    if (layout) out.layout = true;
    return out;
  });
}

/**
 * pptxtojson's layoutElements are the layout's own shapes followed by the master's; the master's are drawn first.
 * The layout's run is found by the cNvPr ids of the layout's shapes (ids repeat between parts, so only as a prefix).
 */
function splitLayoutElements(elements: readonly PjElement[], part: SlidePart): { master: PjElement[]; layout: PjElement[] } {
  if (part.masterShapesHidden) return { master: [], layout: [...elements] };
  const remaining = part.layoutShapes.slice();
  let count = 0;
  while (count < elements.length) {
    const id = String(elements[count].id ?? '');
    const match = remaining.findIndex((ids) => ids.includes(id));
    if (match < 0) break;
    remaining.splice(match, 1);
    count++;
  }
  return { master: elements.slice(count), layout: elements.slice(0, count) };
}

function normaliseSlide(raw: PjSlide, index: number, part: SlidePart, ctx: NormaliseContext, size: { width: number; height: number }): PptxSlide {
  const { master, layout } = splitLayoutElements(raw.layoutElements ?? [], part);
  const layoutElements = [...normaliseElements(master, ctx, true), ...normaliseElements(layout, ctx, true)];
  // The slide's own charts, links and frames apply to its own elements only (ids repeat between parts).
  const own: SlidePart = { ...part, frames: [...(part.frames ?? [])] };
  ctx.part = own;
  const elements = normaliseElements(raw.elements, ctx);
  ctx.part = undefined;
  // Frames pptxtojson drew nothing for go on top, in document order.
  for (const frame of own.frames ?? []) elements.push(frameElement(frame, Number.MAX_SAFE_INTEGER));
  if (part.damaged) {
    elements.push(frameElement({ id: '', label: 'This slide is damaged and cannot be shown', left: 0, top: 0, ...size }, Number.MAX_SAFE_INTEGER));
  }
  return {
    index,
    hidden: part.hidden,
    background: normaliseBackground(raw.fill, ctx),
    elements: [...layoutElements, ...elements],
    notes: part.notes,
    ...(part.comments?.length ? { comments: part.comments } : {}),
  };
}

function buildDocument(outline: DeckOutline, parsed: ParsedDeck, missing: ReadonlySet<string>): PptxDocument {
  const ctx: NormaliseContext = { lossy: outline.lossy, pictures: new Map(), missing, themeColors: parsed.themeColors ?? [] };
  // The outline mirrors pptxtojson's slide list; should they ever disagree, keep pptxtojson's order without outline.
  const aligned = outline.parts.length === parsed.slides.length;
  const order = aligned ? outline.order : parsed.slides.map((_slide, i) => i);

  const size = (value: number, fallback: number): number => (Number.isFinite(value) && value > 0 ? value : fallback);
  // 10 x 7.5 inches: PowerPoint's size when presentation.xml gives none.
  const slideSize = { width: size(parsed.size?.width, 720), height: size(parsed.size?.height, 540) };
  const slides = order.map((i, index) => normaliseSlide(parsed.slides[i], index, (aligned && outline.parts[i]) || NO_PART, ctx, slideSize));
  const infos = order.map((i, index): PptxSlideInfo => {
    const part = (aligned && outline.parts[i]) || NO_PART;
    const info: PptxSlideInfo = { index, title: part.title, hidden: part.hidden, hasNotes: part.notes.trim() !== '' };
    if (aligned && outline.names[i]) info.part = outline.names[i];
    if (part.comments?.length) info.comments = countComments(part.comments);
    return info;
  });

  const meta: PptxDeckMeta = {
    width: slideSize.width,
    height: slideSize.height,
    slideCount: slides.length,
    slides: infos,
    themeColors: parsed.themeColors ?? [],
    fonts: [...new Set([...outline.fonts, ...(parsed.usedFonts ?? [])])],
    lossy: LOSSY_ORDER.filter((feature) => ctx.lossy.has(feature)),
    ...(aligned && outline.sections.length > 0 ? { sections: outline.sections } : {}),
  };

  return {
    meta,
    getSlide(index: number): PptxSlide {
      const slide = Number.isInteger(index) ? slides[index] : undefined;
      if (!slide) {
        throw new RangeError(`There is no slide ${index + 1}: the presentation has ${slides.length} slide${slides.length === 1 ? '' : 's'}.`);
      }
      return slide;
    },
  };
}

// ===== ERRORS =====

const ZIP_SIGNATURE = [0x50, 0x4b];
const OLE_SIGNATURE = [0xd0, 0xcf, 0x11, 0xe0, 0xa1, 0xb1, 0x1a, 0xe1];

function startsWith(data: Uint8Array, sig: number[]): boolean {
  if (data.length < sig.length) return false;
  return sig.every((b, i) => data[i] === b);
}

/**
 * An OLE2 compound file renamed .pptx: an encrypted (password-protected) Office file keeps its package in an
 * `EncryptionInfo` / `EncryptedPackage` pair of streams; a PowerPoint 97-2003 file has a `PowerPoint Document` stream.
 * Stream names are UTF-16 in the compound file's directory.
 */
function describeCompoundFile(data: Uint8Array): string {
  const bytes = Buffer.from(data.buffer, data.byteOffset, data.byteLength);
  if (bytes.includes(Buffer.from('EncryptionInfo', 'utf16le'))) {
    return (
      'This presentation is password-protected (encrypted), so FileStudio cannot open it. Open it in PowerPoint, ' +
      'remove the password (File > Info > Protect Presentation > Encrypt with Password) and save it again.'
    );
  }
  if (bytes.includes(Buffer.from('PowerPoint Document', 'utf16le'))) {
    return (
      'This is a legacy PowerPoint 97-2003 presentation (.ppt) renamed to .pptx, which FileStudio cannot open. ' +
      'Open it in PowerPoint and save it as a .pptx presentation.'
    );
  }
  return (
    'This file is not an Office Open XML (.pptx) package. It is either password-protected/encrypted or a legacy ' +
    'PowerPoint 97-2003 (.ppt) file renamed to .pptx. Open it in PowerPoint and save it as a .pptx presentation.'
  );
}

/** Up-front check that gives users a clear reason instead of a zip parser error. */
function assertLooksLikePptx(data: Uint8Array): void {
  if (data.length === 0) throw new Error('The file is empty (0 bytes), so there is nothing to display.');
  if (startsWith(data, OLE_SIGNATURE)) throw new Error(describeCompoundFile(data));
  if (!startsWith(data, ZIP_SIGNATURE)) {
    throw new Error('This file is not a valid .pptx presentation (it is not a ZIP package). It may be corrupted or in a different format.');
  }
}

/** The ZIP opened: check it holds a presentation pptxtojson can read (it expects these exact part names). */
async function assertPresentationPackage(pkg: PptxPackage): Promise<void> {
  if (!pkg.has('ppt/presentation.xml')) {
    if (pkg.has('word/document.xml')) {
      throw new Error('This file is not a valid .pptx presentation: its ZIP package holds a Word document (it may be a .docx file renamed to .pptx).');
    }
    if (pkg.has('xl/workbook.xml')) {
      throw new Error('This file is not a valid .pptx presentation: its ZIP package holds an Excel workbook (it may be an .xlsx file renamed to .pptx).');
    }
    throw new Error(
      'This file is not a valid .pptx presentation: its ZIP package has no PowerPoint presentation part (it may be another kind of file renamed to .pptx).',
    );
  }
  if (!pkg.has('[Content_Types].xml')) {
    throw new Error('This file is not a valid .pptx presentation: its ZIP package has no content-type list, so it is damaged or incomplete.');
  }
  const presentation = (await pkg.text('ppt/presentation.xml')) ?? '';
  if (/purl\.oclc\.org\/ooxml\/presentationml\/main/.test(presentation.slice(0, 4000))) {
    throw new Error(
      'This presentation is saved in the Strict Open XML format, which FileStudio cannot read. Open it in PowerPoint and ' +
        'save it as a standard PowerPoint Presentation (.pptx).',
    );
  }
}

/** jszip (and the inflate code it uses) on a truncated or damaged package. */
const ZIP_DAMAGED_RE =
  /corrupted zip|central dir|end of data reached|invalid signature|size mismatch|crc32|missing \d+ bytes|is this a zip file|invalid (?:stored block|block type|distance|code|literal)|incorrect header check|unexpected end of (?:file|data)/i;

/**
 * Readable reason for a parse failure, worded like assertLooksLikePptx. The library's own text ("Cannot read
 * properties of undefined (reading 'attrs')") is never shown: it stays available as the error's `cause`.
 */
function describeFailure(err: unknown): string {
  const raw = (err instanceof Error ? err.message : String(err)).replace(/\s+/g, ' ').trim();
  if (/encrypted zip/i.test(raw)) {
    return 'This file is not a valid .pptx presentation: its ZIP package is encrypted.';
  }
  if (ZIP_DAMAGED_RE.test(raw)) {
    return 'This file is not a valid .pptx presentation: its ZIP package is damaged (truncated or corrupted), so it cannot be read.';
  }
  return 'This presentation could not be read: part of its content is missing, damaged or not valid PowerPoint XML.';
}

/** The bytes as an ArrayBuffer for pptxtojson (no copy when `data` spans its whole buffer). */
function toArrayBuffer(data: Uint8Array): ArrayBuffer {
  if (data.byteOffset === 0 && data.byteLength === data.buffer.byteLength && data.buffer instanceof ArrayBuffer) return data.buffer;
  return data.slice().buffer;
}

// ===== REPAIR (before pptxtojson) =====

const REL_NS = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
/** A slide with nothing on it: stands in for a slide part that is missing or not readable XML. */
const EMPTY_SLIDE =
  '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
  '<p:sld xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" ' +
  'xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main"><p:cSld><p:spTree><p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/>' +
  '<p:nvPr/></p:nvGrpSpPr><p:grpSpPr/></p:spTree></p:cSld></p:sld>';

/**
 * pptxtojson fails on the whole deck for one missing picture or one damaged slide, drops SVG-only pictures and the
 * slide jump actions of text runs. The package is patched for it (only when needed: re-zipping costs time):
 *  - a missing or unreadable slide part becomes an empty slide (the outline marks it damaged);
 *  - a missing picture part becomes an empty part (normalisation shows a "missing" placeholder);
 *  - `<a:blip>` with only the SVG extension gets that SVG as its picture;
 *  - `<a:hlinkClick r:id="" action="ppaction://hlinkshowjump?jump=…">` gets a relationship whose target is the action
 *    after a '#' ('#ppaction://…'), which pptxtojson then writes as the link of the text run (the webview follows it).
 * Returns the bytes for pptxtojson and the package paths of the missing pictures.
 */
async function repairPackage(zip: JSZip, pkg: PptxPackage, data: Uint8Array): Promise<{ data: ArrayBuffer; missing: Set<string> }> {
  const missing = new Set<string>();
  let changed = false;
  const layouts = pkg.names.filter((name) => /^ppt\/slideLayouts\/slideLayout\d+\.xml$/i.test(name));
  for (const path of await parsedSlideOrder(pkg)) {
    const slash = path.lastIndexOf('/');
    const relsPath = `${path.slice(0, slash + 1)}_rels/${path.slice(slash + 1)}.rels`;
    let relsXml = await pkg.text(relsPath);
    if (relsXml === null && layouts.length > 0) {
      relsXml = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="${REL_NS}/slideLayout" Target="../slideLayouts/${layouts[0].slice(layouts[0].lastIndexOf('/') + 1)}"/></Relationships>`;
      zip.file(relsPath, relsXml);
      changed = true;
    }
    const xml = (await pkg.text(path)) ?? '';
    if (!isReadableSlide(xml)) {
      zip.file(path, EMPTY_SLIDE);
      changed = true;
      continue;
    }
    let added = 0;
    const newRels: string[] = [];
    const fixed = xml
      .replace(/<a:blip\b([^>]*?)(\/?)>/g, (tag: string, attrs: string, selfClosing: string, offset: number) => {
        if (selfClosing || /\br:(?:embed|link)=/.test(attrs)) return tag;
        const end = xml.indexOf('</a:blip>', offset);
        const svg = end > 0 ? /<\w+:svgBlip\b[^>]*\br:embed="([^"]+)"/.exec(xml.slice(offset, end)) : null;
        return svg ? `<a:blip r:embed="${svg[1]}"${attrs}>` : tag;
      })
      .replace(/<a:hlinkClick\b([^>]*?)(\/?)>/g, (tag: string, attrs: string, selfClosing: string) => {
        const a = attrsOf(tag);
        if (a['r:id'] || !/^ppaction:\/\/hlinkshowjump\?jump=\w+$/i.test(a.action ?? '')) return tag;
        const id = `rIdFsJump${++added}`;
        // As an in-page '#' link: the webview's sanitizer keeps it (it drops the unknown ppaction: scheme).
        newRels.push(`<Relationship Id="${id}" Type="${REL_NS}/hyperlink" Target="#${escapeXml(a.action)}" TargetMode="External"/>`);
        return `<a:hlinkClick r:id="${id}"${attrs.replace(/\s*\br:id\s*=\s*(?:"[^"]*"|'[^']*')/, '')}${selfClosing}>`;
      });
    if (fixed !== xml) {
      zip.file(path, fixed);
      changed = true;
    }
    if (newRels.length > 0 && relsXml) {
      zip.file(relsPath, relsXml.replace(/<\/Relationships>\s*$/, `${newRels.join('')}</Relationships>`));
    }
  }
  // Pictures of slides, layouts and masters that are not in the package.
  for (const name of pkg.names) {
    const m = /^(ppt\/(?:slides|slideLayouts|slideMasters)\/)_rels\/([^/]+)\.rels$/i.exec(name);
    if (!m) continue;
    for (const rel of await pkg.rels(m[1] + m[2])) {
      if (rel.type !== 'image' || rel.external || !rel.target || pkg.has(rel.target) || missing.has(rel.target)) continue;
      missing.add(rel.target);
      zip.file(rel.target, new Uint8Array(0));
      changed = true;
    }
  }
  return { data: changed ? toArrayBuffer(await zip.generateAsync({ type: 'uint8array' })) : toArrayBuffer(data), missing };
}

// ===== TEXT MARKUP (around pptxtojson) =====
//
// pptxtojson drops soft line breaks (<a:br>), tabs (4 spaces), highlights, underline styles other than single,
// bullets inherited from the layout / master, numbering schemes and start values, the theme hyperlink colour, 90° /
// 270° vertical text and outlines without an explicit width, and it blends tints / shades in HSL (PowerPoint blends in
// linear RGB). Before parsing, the slide, layout, master, diagram-drawing and table-style parts are patched for it
// (patchMarkup); what pptxtojson cannot carry travels as private-use marker characters in the run text and becomes HTML
// afterwards (fixMarkup).

/** Marker characters (Unicode private use; the deck's own characters in this range are removed). */
const MARK = {
  br: '\uE000',
  tab: '\uE001',
  /** open + CSS + sep … close: a styled span (highlight, underline style). */
  open: '\uE002',
  sep: '\uE003',
  close: '\uE004',
  /** cell + 'top,right,bottom,left' (pt) + sep: the margins of a table cell. */
  cell: '\uE005',
  vert: '\uE006',
  vert270: '\uE007',
  /** bullet + CSS + sep + bullet text + bulletEnd: the bullet or number of a paragraph. */
  bullet: '\uE008',
  bulletEnd: '\uE009',
} as const;
const MARK_RE = /[\uE000-\uE009]/g;

const SCHEME_NAMES = ['dk1', 'lt1', 'dk2', 'lt2', 'accent1', 'accent2', 'accent3', 'accent4', 'accent5', 'accent6', 'hlink', 'folHlink'];
/** Outline width (EMU) PowerPoint draws for an outline without a width: 0.75 pt. */
const DEFAULT_LINE_EMU = 9525;

interface ThemeInfo {
  /** Scheme colours (dk1 … folHlink) as RRGGBB. */
  colors: Map<string, string>;
  /** Line widths (EMU) of the theme line styles (lnRef idx 1, 2, 3). */
  lineWidths: number[];
}

interface PlaceholderStyle {
  type: string;
  idx: string;
  /** Inner XML of the placeholder's a:lstStyle. */
  lstStyle: string;
}

interface MasterInfo {
  theme: ThemeInfo;
  clrMap: Record<string, string>;
  placeholders: PlaceholderStyle[];
  titleStyle: string;
  bodyStyle: string;
  otherStyle: string;
}

interface PartMarkup {
  master: MasterInfo;
  /** Slides: placeholders of the slide's layout (bullets are inherited through layout and master). */
  layout?: PlaceholderStyle[];
  /** presentation.xml defaultTextStyle (text that is not in a placeholder). */
  defaultStyle: string;
}

/** Bullet / numbering state of one text body: the counter of each level; whether its empty paragraphs are sized. */
type ListState = Array<{ key: string; n: number } | undefined> & { sizeEmpty?: boolean };

function readTheme(xml: string): ThemeInfo {
  const colors = new Map<string, string>();
  for (const name of SCHEME_NAMES) {
    const m = new RegExp(`<a:${name}>\\s*<a:(?:srgbClr\\b[^>]*?\\bval|sysClr\\b[^>]*?\\blastClr)="([0-9A-Fa-f]{6})"`).exec(xml);
    if (m) colors.set(name, m[1].toUpperCase());
  }
  const list = /<a:lnStyleLst>([\s\S]*?)<\/a:lnStyleLst>/.exec(xml)?.[1] ?? '';
  const lineWidths = [...list.matchAll(/<a:ln\b[^>]*>/g)].map((m) => Number(attrsOf(m[0]).w) || DEFAULT_LINE_EMU);
  return { colors, lineWidths };
}

/** Placeholders of a layout or master with their list styles. */
function placeholderStyles(xml: string): PlaceholderStyle[] {
  const out: PlaceholderStyle[] = [];
  for (const m of xml.matchAll(/<p:sp\b[^>]*>[\s\S]*?<\/p:sp>/g)) {
    const ph = /<p:ph\b[^>]*>/.exec(m[0]);
    if (!ph) continue;
    const a = attrsOf(ph[0]);
    out.push({ type: a.type ?? 'obj', idx: a.idx ?? '', lstStyle: /<a:lstStyle>([\s\S]*?)<\/a:lstStyle>/.exec(m[0])?.[1] ?? '' });
  }
  return out;
}

/** `<a:lvlNpPr>` (N = level + 1) of a list style, '' when there is none. */
function levelStyle(styles: string, lvl: number): string {
  if (!styles) return '';
  const n = lvl + 1;
  return new RegExp(`<a:lvl${n}pPr\\b[^>]*?(?:/>|>[\\s\\S]*?</a:lvl${n}pPr>)`).exec(styles)?.[0] ?? '';
}

/** Scheme colour name -> RRGGBB through the master's colour map (tx1 -> dk1, bg1 -> lt1, …). */
function schemeColor(name: string, markup: PartMarkup): string | undefined {
  const mapped = /^(?:tx|bg)[12]$/.test(name) ? (markup.master.clrMap[name] ?? { tx1: 'dk1', tx2: 'dk2', bg1: 'lt1', bg2: 'lt2' }[name]) : name;
  return markup.master.theme.colors.get(mapped ?? name);
}

// ----- colours: tint / shade in linear RGB -----

const toLinear = (c: number): number => (c <= 0.04045 ? c / 12.92 : ((c + 0.055) / 1.055) ** 2.4);
const fromLinear = (c: number): number => (c <= 0.0031308 ? c * 12.92 : 1.055 * c ** (1 / 2.4) - 0.055);
const clamp01 = (c: number): number => Math.min(1, Math.max(0, c));

function rgbToHsl([r, g, b]: number[]): number[] {
  const max = Math.max(r, g, b);
  const min = Math.min(r, g, b);
  const l = (max + min) / 2;
  if (max === min) return [0, 0, l];
  const d = max - min;
  const s = l > 0.5 ? d / (2 - max - min) : d / (max + min);
  const h = max === r ? (g - b) / d + (g < b ? 6 : 0) : max === g ? (b - r) / d + 2 : (r - g) / d + 4;
  return [h / 6, s, l];
}

function hslToRgb([h, s, l]: number[]): number[] {
  if (s === 0) return [l, l, l];
  const q = l < 0.5 ? l * (1 + s) : l + s - l * s;
  const p = 2 * l - q;
  const hue = (t: number): number => {
    const x = t < 0 ? t + 1 : t > 1 ? t - 1 : t;
    return x < 1 / 6 ? p + (q - p) * 6 * x : x < 1 / 2 ? q : x < 2 / 3 ? p + (q - p) * (2 / 3 - x) * 6 : p;
  };
  return [hue(h + 1 / 3), hue(h), hue(h - 1 / 3)];
}

/**
 * A colour element with a tint or shade as an srgbClr (DrawingML: tint / shade blend toward white / black in linear
 * RGB; lum / sat in HSL), keeping its alpha. null when it cannot be worked out here (placeholder colour, other
 * transforms): pptxtojson then reads it as before.
 */
function tintedColor(tag: string, attrs: Record<string, string>, inner: string, markup: PartMarkup): string | null {
  const base = tag === 'srgbClr' ? attrs.val : tag === 'sysClr' ? attrs.lastClr : schemeColor(attrs.val ?? '', markup);
  if (!base || !/^[0-9A-Fa-f]{6}$/.test(base)) return null;
  let rgb = [0, 2, 4].map((i) => parseInt(base.slice(i, i + 2), 16) / 255);
  const kept: string[] = [];
  for (const m of inner.matchAll(/<a:(\w+)\b[^>]*\/>/g)) {
    const raw = attrsOf(m[0]).val ?? '';
    const v = raw.endsWith('%') ? parseFloat(raw) / 100 : Number(raw) / 100000;
    if (!Number.isFinite(v) && !/^alpha/.test(m[1])) return null;
    const hsl = rgbToHsl(rgb);
    switch (m[1]) {
      case 'tint':
        rgb = rgb.map((c) => fromLinear(toLinear(c) * v + 1 - v));
        break;
      case 'shade':
        rgb = rgb.map((c) => fromLinear(toLinear(c) * v));
        break;
      case 'lumMod':
        rgb = hslToRgb([hsl[0], hsl[1], clamp01(hsl[2] * v)]);
        break;
      case 'lumOff':
        rgb = hslToRgb([hsl[0], hsl[1], clamp01(hsl[2] + v)]);
        break;
      case 'satMod':
        rgb = hslToRgb([hsl[0], clamp01(hsl[1] * v), hsl[2]]);
        break;
      case 'satOff':
        rgb = hslToRgb([hsl[0], clamp01(hsl[1] + v), hsl[2]]);
        break;
      case 'alpha':
      case 'alphaMod':
      case 'alphaOff':
        kept.push(m[0]);
        break;
      default:
        return null;
    }
    rgb = rgb.map(clamp01);
  }
  const hex = rgb
    .map((c) => Math.round(c * 255).toString(16).padStart(2, '0'))
    .join('')
    .toUpperCase();
  return kept.length ? `<a:srgbClr val="${hex}">${kept.join('')}</a:srgbClr>` : `<a:srgbClr val="${hex}"/>`;
}

/** Style references (p:style, background references) are read by pptxtojson by their own paths: left as they are. */
const COLOR_RE =
  /<(a|p):(fillRef|lnRef|effectRef|fontRef|bgRef)\b[^>]*?(?<!\/)>[\s\S]*?<\/\1:\2>|<a:(schemeClr|srgbClr|sysClr)((?:\s[^>]*?)?)(?<!\/)>([\s\S]*?)<\/a:\3>/g;

function fixTints(xml: string, markup: PartMarkup): string {
  if (!/<a:(?:tint|shade)\b/.test(xml)) return xml;
  return xml.replace(COLOR_RE, (all: string, _ns?: string, ref?: string, tag?: string, attrs?: string, inner?: string) => {
    if (ref || !tag || !/<a:(?:tint|shade)\b/.test(inner ?? '') || !/^(?:\s*<a:\w+\b[^>]*\/>)*\s*$/.test(inner ?? '')) return all;
    return tintedColor(tag, attrsOf(attrs ?? ''), inner ?? '', markup) ?? all;
  });
}

// ----- outlines without a width -----

/** `<a:ln>` of a shape / picture without `w`: the theme line style width (style lnRef) or 0.75 pt, when it is drawn. */
function fixOutlines(xml: string, markup: PartMarkup): string {
  return xml.replace(/<p:(sp|cxnSp|pic)\b[^>]*>[\s\S]*?<\/p:\1>/g, (shape: string) => {
    const spPr = /<p:spPr\b[^>]*>[\s\S]*?<\/p:spPr>/.exec(shape);
    if (!spPr) return shape;
    const ln = /<a:ln\b([^>]*?)(\/?)>/.exec(spPr[0]);
    if (!ln || /\bw\s*=/.test(ln[1])) return shape;
    const lnRef = Number(firstTagAttrs(shape, 'a:lnRef').idx) || 0;
    const end = ln[2] ? -1 : spPr[0].indexOf('</a:ln>', ln.index);
    const content = end < 0 ? '' : spPr[0].slice(ln.index, end);
    const filled = /<a:(?:solidFill|gradFill|pattFill)\b/.test(content);
    if (/<a:noFill\b/.test(content) || (!filled && lnRef === 0)) return shape;
    const width = lnRef > 0 ? (markup.master.theme.lineWidths[lnRef - 1] ?? DEFAULT_LINE_EMU) : DEFAULT_LINE_EMU;
    const fixed = `${spPr[0].slice(0, ln.index)}<a:ln w="${width}"${ln[1]}${ln[2]}>${spPr[0].slice(ln.index + ln[0].length)}`;
    return shape.replace(spPr[0], () => fixed);
  });
}

// ----- text: runs, bullets -----

/** Symbol-font bullet characters (Wingdings / Symbol code points) -> Unicode. */
const SYMBOL_BULLETS: Record<number, string> = {
  0x6c: '\u25CF', // l: black circle
  0x6e: '\u25A0', // n: black square
  0x71: '\u2751', // q: shadowed box
  0x75: '\u25C6', // u: black diamond
  0x76: '\u2756', // v: diamond of four diamonds
  0xa7: '\u25AA', // §: small black square
  0xb7: '\u2022', // ·: bullet (Symbol)
  0xd8: '\u27A2', // Ø: arrowhead
  0xe8: '\u2794', // è: arrow
  0xfc: '\u2714', // ü: check mark
};
const SYMBOL_FONTS = /^(?:wingdings(?: [23])?|webdings|symbol)$/i;

function alphaNumber(n: number): string {
  const letter = String.fromCharCode(97 + ((n - 1) % 26));
  return letter.repeat(Math.floor((n - 1) / 26) + 1);
}

function romanNumber(n: number): string {
  const table: Array<[number, string]> = [
    [1000, 'm'],
    [900, 'cm'],
    [500, 'd'],
    [400, 'cd'],
    [100, 'c'],
    [90, 'xc'],
    [50, 'l'],
    [40, 'xl'],
    [10, 'x'],
    [9, 'ix'],
    [5, 'v'],
    [4, 'iv'],
    [1, 'i'],
  ];
  let out = '';
  for (const [value, digits] of table) {
    while (n >= value) {
      out += digits;
      n -= value;
    }
  }
  return out;
}

/** The text of number `n` of an a:buAutoNum scheme ('alphaUcPeriod', 3 -> 'C.'). */
function autoNumber(scheme: string, n: number): string {
  const m = /^(arabic|alphaLc|alphaUc|romanLc|romanUc)(ParenBoth|ParenR|Period|Plain|Minus)?/.exec(scheme);
  const kind = m?.[1] ?? 'arabic';
  let s = kind === 'arabic' ? String(n) : kind.startsWith('alpha') ? alphaNumber(n) : romanNumber(n);
  if (kind.endsWith('Uc')) s = s.toUpperCase();
  switch (m?.[2]) {
    case 'ParenBoth':
      return `(${s})`;
    case 'ParenR':
      return `${s})`;
    case 'Plain':
      return s;
    case 'Minus':
      return `- ${s} -`;
    default:
      return `${s}.`;
  }
}

/** The first bullet element of one property group found in the paragraph's style chain. */
function bulletProp(chain: string[], re: RegExp): string {
  for (const style of chain) {
    const m = re.exec(style);
    if (m) return m[0];
  }
  return '';
}

/**
 * The bullet of a paragraph (resolved through the paragraph, its shape, the layout and master placeholders and the
 * master text styles, each property on its own), as the CSS and text of its marker; numbering advances `state`.
 */
function paragraphBullet(chain: string[], lvl: number, state: ListState): { css: string; text: string; color: string } | undefined {
  const type = bulletProp(chain, /<a:bu(?:None|Char|AutoNum|Blip)\b[^>]*>/);
  state.length = Math.min(state.length, lvl + 1);
  if (!type || type.startsWith('<a:buNone')) {
    state[lvl] = undefined;
    return undefined;
  }
  const a = attrsOf(type);
  let text = '\u2022';
  const css: string[] = [];
  if (type.startsWith('<a:buAutoNum')) {
    const scheme = a.type ?? 'arabicPeriod';
    const start = Math.max(1, Number(a.startAt) || 1);
    const key = `${scheme}:${start}`;
    const prev = state[lvl];
    const n = prev && prev.key === key ? prev.n + 1 : start;
    state[lvl] = { key, n };
    text = autoNumber(scheme, n);
  } else {
    state[lvl] = undefined;
    if (type.startsWith('<a:buChar')) text = a.char || '\u2022';
  }
  const font = bulletProp(chain, /<a:buFont(?:Tx)?\b[^>]*>/);
  const face = font.startsWith('<a:buFontTx') ? '' : (attrsOf(font).typeface ?? '');
  if (face && SYMBOL_FONTS.test(face) && type.startsWith('<a:buChar')) {
    const code = text.codePointAt(0) ?? 0;
    text = SYMBOL_BULLETS[code >= 0xf000 && code <= 0xf0ff ? code - 0xf000 : code] ?? '\u2022';
  } else if (face && !face.startsWith('+') && !SYMBOL_FONTS.test(face)) {
    css.push(`font-family:'${face.replace(/['"<>&;\\]/g, '')}'`);
  }
  const size = bulletProp(chain, /<a:buSz(?:Tx|Pct|Pts)\b[^>]*>/);
  const sizeVal = attrsOf(size).val ?? '';
  if (size.startsWith('<a:buSzPct')) {
    const pct = sizeVal.endsWith('%') ? parseFloat(sizeVal) : Number(sizeVal) / 1000;
    if (pct > 0 && pct !== 100) css.push(`font-size:${Math.round(pct * 10) / 10}%`);
  } else if (size.startsWith('<a:buSzPts')) {
    const pts = Number(sizeVal) / 100;
    if (pts > 0) css.push(`font-size:${pts}pt`);
  }
  const clr = bulletProp(chain, /<a:buClrTx\b[^>]*>|<a:buClr\b[^>]*>[\s\S]*?<\/a:buClr>/);
  const color = clr.startsWith('<a:buClr>') || clr.startsWith('<a:buClr ') ? clr.replace(/^<a:buClr\b[^>]*>|<\/a:buClr>$/g, '') : '';
  return { css: css.join(';'), text, color };
}

/** A run property element with the given fill (other fills of the run, not of its text outline, removed). */
function withFill(rPr: string, fill: string): string {
  const base = (rPr || '<a:rPr/>').replace(
    /<a:ln\b[^>]*?(?:\/>|>[\s\S]*?<\/a:ln>)|<a:(solidFill|gradFill|pattFill)\b[^>]*>[\s\S]*?<\/a:\1>|<a:(?:noFill|grpFill)\s*\/>/g,
    (m: string) => (m.startsWith('<a:ln') ? m : ''),
  );
  return base.endsWith('/>') ? `${base.slice(0, -2)}>${fill}</a:rPr>` : base.replace(/^<a:rPr\b[^>]*>/, (open: string) => open + fill);
}

/** CSS of a DrawingML underline other than single (pptxtojson draws `sng` itself), '' for none. */
function underlineCss(u: string | undefined): string {
  if (!u || u === 'none' || u === 'sng') return '';
  const style = u === 'dbl' ? 'double' : /^wavy/.test(u) ? 'wavy' : /^dotted/.test(u) ? 'dotted' : /^(?:dash|dotDash|dotDotDash)/.test(u) ? 'dashed' : 'solid';
  return `text-decoration-line:underline;text-decoration-style:${style}${/heavy$/i.test(u) ? ';text-decoration-thickness:0.1em' : ''}`;
}

const RPR_RE = /<a:rPr\b[^>]*?(?:\/>|>[\s\S]*?<\/a:rPr>)/;

/** One a:r / a:fld / a:br of a paragraph as an a:r pptxtojson keeps in order, with its markers. */
function patchRun(markup: PartMarkup, tag: string | undefined, inner: string | undefined, brInner: string | undefined): string {
  if (!tag) return `<a:r>${RPR_RE.exec(brInner ?? '')?.[0] ?? ''}<a:t>${MARK.br}</a:t></a:r>`;
  const content = inner ?? '';
  let rPr = RPR_RE.exec(content)?.[0] ?? '';
  const t = /<a:t>([\s\S]*?)<\/a:t>|<a:t\s*\/>/.exec(content);
  const css: string[] = [];
  const highlight = /<a:highlight>\s*<a:(srgbClr|schemeClr)\b[^>]*?\bval="(\w+)"/.exec(rPr);
  const highlightColor = highlight ? (highlight[1] === 'srgbClr' ? highlight[2] : schemeColor(highlight[2], markup)) : undefined;
  if (highlightColor && /^[0-9A-Fa-f]{6}$/.test(highlightColor)) css.push(`background-color:#${highlightColor}`);
  const underline = underlineCss(firstTagAttrs(rPr, 'a:rPr').u);
  if (underline) css.push(underline);
  // Hyperlinks take the theme hyperlink colour, unless PowerPoint's "use the text colour" extension is set.
  if (/<a:hlinkClick\b/.test(rPr) && !/<\w+:hlinkClr\b[^>]*\bval="tx"/.test(rPr)) rPr = withFill(rPr, '<a:solidFill><a:schemeClr val="hlink"/></a:solidFill>');
  if (!t) return `<a:r>${rPr}</a:r>`;
  let text = (t[1] ?? '').replace(MARK_RE, '').replace(/\t|&#0*9;|&#x0*9;/gi, MARK.tab);
  if (css.length && text) text = `${MARK.open}${css.join(';')}${MARK.sep}${text}${MARK.close}`;
  return `<a:r>${rPr}<a:t>${text}</a:t></a:r>`;
}

const ZERO_WIDTH_SPACE = String.fromCharCode(0x200b);
const RUN_RE = /<a:(r|fld)\b[^>]*>([\s\S]*?)<\/a:\1>|<a:br\b[^>]*?(?:\/>|>([\s\S]*?)<\/a:br>)/g;
const BULLET_TYPE_RE = /<a:buChar\b[^>]*\/>|<a:buAutoNum\b[^>]*\/>|<a:buBlip\b[^>]*?(?:\/>|>[\s\S]*?<\/a:buBlip>)/g;

/** One paragraph: runs patched, its bullet (own or inherited) drawn as a marker run instead of a list. */
function patchParagraph(p: string, markup: PartMarkup, chain: (lvl: number) => string[], state: ListState): string {
  const m = /^(<a:p\b[^>]*>)([\s\S]*)<\/a:p>$/.exec(p);
  if (!m) return p;
  const pPrMatch = /^\s*<a:pPr\b[^>]*?(?:\/>|>[\s\S]*?<\/a:pPr>)/.exec(m[2]);
  const pPr = pPrMatch ? pPrMatch[0].trim() : '';
  const lvl = Math.min(8, Math.max(0, Number(firstTagAttrs(pPr, 'a:pPr').lvl) || 0));
  const rest = pPrMatch ? m[2].slice(pPrMatch[0].length) : m[2];
  let runs = rest.replace(RUN_RE, (_all: string, tag?: string, inner?: string, brInner?: string) => patchRun(markup, tag, inner, brInner));
  // An empty paragraph is a line of its end-of-paragraph size (pptxtojson would give it the inherited size).
  const end = /<a:endParaRPr\b[^>]*?(?:\/>|>[\s\S]*?<\/a:endParaRPr>)/.exec(runs);
  if (end && state.sizeEmpty && !/<a:r>/.test(runs)) runs = `<a:r>${end[0].replace(/^<a:endParaRPr\b/, '<a:rPr').replace(/<\/a:endParaRPr>$/, '</a:rPr>')}<a:t>${ZERO_WIDTH_SPACE}</a:t></a:r>${runs}`;
  // Empty paragraphs get no bullet and do not count in a numbered list.
  const bullet = /<a:t>[^<]/.test(rest) ? paragraphBullet([pPr, ...chain(lvl)], lvl, state) : undefined;
  let marker = '';
  if (bullet) {
    const first = /<a:(?:r|fld)\b[^>]*>\s*(<a:rPr\b[^>]*?(?:\/>|>[\s\S]*?<\/a:rPr>))?/.exec(rest)?.[1] ?? '<a:rPr/>';
    // The marker takes the size, font and colour of the first run (its text colour, not the hyperlink colour);
    // never its underline, highlight or link.
    let rPr = first
      .replace(/\s(?:u|strike|baseline)="[^"]*"/g, '')
      .replace(/<a:(highlight|hlinkClick|hlinkMouseOver)\b[^>]*?(?:\/>|>[\s\S]*?<\/a:\1>)/g, '');
    if (bullet.color) rPr = withFill(rPr, `<a:solidFill>${bullet.color}</a:solidFill>`);
    marker = `<a:r>${rPr}<a:t>${MARK.bullet}${bullet.css}${MARK.sep}${escapeXml(bullet.text)}${MARK.bulletEnd}</a:t></a:r>`;
  }
  return `${m[1]}${pPr.replace(BULLET_TYPE_RE, '')}${marker}${runs}</a:p>`;
}

const PARAGRAPH_RE = /<a:p\b[^>]*?\/>|<a:p\b[^>]*>[\s\S]*?<\/a:p>/g;

/** A text body (p:txBody, a:txBody of a table cell, dsp:txBody): every paragraph, and the vertical text marker. */
function patchTextBody(body: string, markup: PartMarkup, chain: (lvl: number) => string[], cell = false): string {
  const state: ListState = [];
  // Empty lines only matter between lines of text (a text body without text stays without), and in table cells.
  state.sizeEmpty = cell || /<a:t>[^<]/.test(body);
  let out = body.replace(PARAGRAPH_RE, (p: string) => patchParagraph(p, markup, chain, state));
  const vert = firstTagAttrs(body, 'a:bodyPr').vert;
  const mark = vert === 'vert' ? MARK.vert : vert === 'vert270' ? MARK.vert270 : '';
  if (mark) out = out.replace('<a:t>', `<a:t>${mark}`);
  return out;
}

const TXSTYLE_OF: Record<string, 'titleStyle' | 'bodyStyle' | 'otherStyle'> = {
  title: 'titleStyle',
  ctrTitle: 'titleStyle',
  dt: 'otherStyle',
  ftr: 'otherStyle',
  sldNum: 'otherStyle',
  hdr: 'otherStyle',
};
const MASTER_TYPE: Record<string, string> = { ctrTitle: 'title', subTitle: 'body', obj: 'body' };

/** The style chain of a shape's paragraphs at level `lvl` (its own pPr comes first, added by the caller). */
function shapeChain(shape: string, markup: PartMarkup, lstStyle: string): (lvl: number) => string[] {
  const ph = /<p:ph\b[^>]*>/.exec(shape);
  const layoutPhs = markup.layout;
  if (!layoutPhs) return (lvl) => [levelStyle(lstStyle, lvl)];
  if (!ph) return (lvl) => [levelStyle(lstStyle, lvl), levelStyle(markup.defaultStyle, lvl)];
  const a = attrsOf(ph[0]);
  const type = a.type ?? 'obj';
  const find = (list: PlaceholderStyle[], t: string, idx: string): PlaceholderStyle | undefined =>
    (idx ? list.find((p) => p.idx === idx) : undefined) ?? list.find((p) => p.type === t);
  const layout = find(layoutPhs, type, a.idx ?? '');
  const master = find(markup.master.placeholders, MASTER_TYPE[type] ?? type, '');
  const txStyle = markup.master[TXSTYLE_OF[type] ?? 'bodyStyle'];
  return (lvl) => [levelStyle(lstStyle, lvl), levelStyle(layout?.lstStyle ?? '', lvl), levelStyle(master?.lstStyle ?? '', lvl), levelStyle(txStyle, lvl)];
}

/**
 * Size, colour and font a placeholder's runs inherit, written into the runs: pptxtojson can take them from the wrong
 * placeholder of the master (it compares the idx numbers of layout and master, which have nothing to do with each other).
 */
function withInherited(body: string, chain: (lvl: number) => string[]): string {
  return body.replace(PARAGRAPH_RE, (p: string) => {
    const lvl = Math.min(8, Math.max(0, Number(firstTagAttrs(p, 'a:pPr').lvl) || 0));
    const styles = chain(lvl).map((style) => /<a:defRPr\b[^>]*?(?:\/>|>[\s\S]*?<\/a:defRPr>)/.exec(style)?.[0] ?? '');
    const sz = styles.map((style) => firstTagAttrs(style, 'a:defRPr').sz).find(Boolean);
    const fill = styles.map((style) => /<a:(solidFill|gradFill)\b[^>]*>[\s\S]*?<\/a:\1>/.exec(style.replace(/<a:ln\b[\s\S]*?<\/a:ln>/g, ''))?.[0]).find(Boolean);
    const latin = styles.map((style) => /<a:latin\b[^>]*?\/>/.exec(style)?.[0]).find(Boolean);
    return p
      .replace(/(<a:r>|<a:fld\b[^>]*>)(\s*)(?=<a:t\b)/g, '$1$2<a:rPr/>')
      .replace(/<a:(rPr|endParaRPr)\b[^>]*?(?:\/>|>[\s\S]*?<\/a:\1>)/g, (own: string, name: string) => {
        const text = own.replace(/<a:ln\b[\s\S]*?<\/a:ln>/g, '');
        const more = `${fill && !/<a:(?:solidFill|gradFill|noFill|pattFill|blipFill|grpFill)\b/.test(text) ? fill : ''}${latin && !/<a:latin\b/.test(text) ? latin : ''}`;
        const open = sz && !firstTagAttrs(own, `a:${name}`).sz ? own.replace(`<a:${name}`, `<a:${name} sz="${sz}"`) : own;
        if (!more) return open;
        return open.endsWith('/>') ? `${open.slice(0, -2)}>${more}</a:${name}>` : open.replace(`</a:${name}>`, `${more}</a:${name}>`);
      });
  });
}

const SHAPE_OR_BODY_RE = /<p:sp\b[^>]*>[\s\S]*?<\/p:sp>|<a:tc\b[^>]*?(?<!\/)>[\s\S]*?<\/a:tc>|<(a|dsp):txBody\b[^>]*>[\s\S]*?<\/\1:txBody>/g;

/** Default table cell margins (EMU): 0.1 in left / right, 0.05 in top / bottom. */
const CELL_MARGINS: Array<[string, number]> = [
  ['marT', 45720],
  ['marR', 91440],
  ['marB', 45720],
  ['marL', 91440],
];

/** A table cell: its text, and its margins (when set) as a marker pptxtojson keeps (fixMarkup -> cell.margin). */
function patchCell(cell: string, markup: PartMarkup): string {
  const out = cell.replace(/<a:txBody\b[^>]*>[\s\S]*?<\/a:txBody>/, (body: string) =>
    patchTextBody(body, markup, (lvl) => [levelStyle(LST_STYLE_RE.exec(body)?.[1] ?? '', lvl)], true),
  );
  const tcPr = firstTagAttrs(out.slice(out.lastIndexOf('<a:tcPr')), 'a:tcPr');
  if (!CELL_MARGINS.some(([name]) => tcPr[name] !== undefined)) return out;
  const margins = CELL_MARGINS.map(([name, def]) => {
    const emu = Number(tcPr[name] ?? def);
    return Math.round(((Number.isFinite(emu) ? emu : def) / EMU_PER_PT) * 100) / 100;
  });
  return out.replace('<a:t>', `<a:t>${MARK.cell}${margins.join(',')}${MARK.sep}`);
}
const LST_STYLE_RE = /<a:lstStyle>([\s\S]*?)<\/a:lstStyle>/;

/** A slide / layout / master / diagram drawing / table styles part patched for pptxtojson (see the section comment). */
function patchPart(xml: string, markup: PartMarkup): string {
  const out = xml.replace(SHAPE_OR_BODY_RE, (block: string) => {
    if (block.startsWith('<a:tc')) return patchCell(block, markup);
    if (!block.startsWith('<p:sp')) return patchTextBody(block, markup, (lvl) => [levelStyle(LST_STYLE_RE.exec(block)?.[1] ?? '', lvl)]);
    return block.replace(/<p:txBody\b[^>]*>[\s\S]*?<\/p:txBody>/, (body: string) => {
      const chain = shapeChain(block, markup, LST_STYLE_RE.exec(body)?.[1] ?? '');
      const ph = /<p:ph\b[^>]*>/.exec(block);
      return patchTextBody(markup.layout && ph ? withInherited(body, chain) : body, markup, chain);
    });
  });
  return fixTints(fixOutlines(out, markup), markup);
}

/**
 * Patches the parts pptxtojson reads (as they are in `zip`, after repairPackage) and returns the package to parse:
 * `data` when nothing changed.
 */
async function patchMarkup(zip: JSZip, data: ArrayBuffer): Promise<ArrayBuffer> {
  const read = async (path: string): Promise<string> => {
    const file = zip.file(path);
    return file ? file.async('string').catch(() => '') : '';
  };
  const relTarget = async (part: string, type: string): Promise<string | undefined> => {
    const slash = part.lastIndexOf('/');
    const rels = await read(`${part.slice(0, slash + 1)}_rels/${part.slice(slash + 1)}.rels`);
    for (const m of rels.matchAll(/<Relationship\b[^>]*>/g)) {
      const a = attrsOf(m[0]);
      if ((a.Type ?? '').endsWith(`/${type}`) && a.TargetMode !== 'External' && a.Target) return resolvePart(part, a.Target);
    }
    return undefined;
  };
  const masters = new Map<string, Promise<MasterInfo>>();
  const masterInfo = (path: string): Promise<MasterInfo> => {
    let info = masters.get(path);
    if (!info) {
      info = (async (): Promise<MasterInfo> => {
        const xml = await read(path);
        const themePath = await relTarget(path, 'theme');
        const txStyle = (name: string): string => new RegExp(`<p:${name}>([\\s\\S]*?)</p:${name}>`).exec(xml)?.[1] ?? '';
        return {
          theme: readTheme(themePath ? await read(themePath) : ''),
          clrMap: firstTagAttrs(xml, 'p:clrMap'),
          placeholders: placeholderStyles(xml),
          titleStyle: txStyle('titleStyle'),
          bodyStyle: txStyle('bodyStyle'),
          otherStyle: txStyle('otherStyle'),
        };
      })();
      masters.set(path, info);
    }
    return info;
  };
  const names = Object.keys(zip.files).filter((name) => !zip.files[name].dir);
  const firstMaster = names.filter((n) => /^ppt\/slideMasters\/slideMaster\d+\.xml$/i.test(n)).sort()[0];
  const fallback: MasterInfo = firstMaster
    ? await masterInfo(firstMaster)
    : { theme: readTheme(''), clrMap: {}, placeholders: [], titleStyle: '', bodyStyle: '', otherStyle: '' };
  const defaultStyle = /<p:defaultTextStyle>([\s\S]*?)<\/p:defaultTextStyle>/.exec(await read('ppt/presentation.xml'))?.[1] ?? '';
  let changed = false;
  if (!zip.file('ppt/tableStyles.xml')) {
    // pptxtojson fails on every table with a style when this part is missing or has another name.
    const other = await relTarget('ppt/presentation.xml', 'tableStyles');
    zip.file('ppt/tableStyles.xml', (other && (await read(other))) || `<a:tblStyleLst xmlns:a="${PML_NAMESPACES.a}"></a:tblStyleLst>`);
    changed = true;
  }
  for (const name of names) {
    let markup: PartMarkup;
    if (/^ppt\/slides\/slide\d+\.xml$/i.test(name)) {
      const layoutPath = await relTarget(name, 'slideLayout');
      const masterPath = layoutPath ? await relTarget(layoutPath, 'slideMaster') : undefined;
      const layout = layoutPath ? placeholderStyles(await read(layoutPath)) : [];
      markup = { master: masterPath ? await masterInfo(masterPath) : fallback, layout, defaultStyle };
    } else if (/^ppt\/slideLayouts\/slideLayout\d+\.xml$/i.test(name)) {
      const masterPath = await relTarget(name, 'slideMaster');
      markup = { master: masterPath ? await masterInfo(masterPath) : fallback, defaultStyle };
    } else if (/^ppt\/slideMasters\/slideMaster\d+\.xml$/i.test(name)) {
      markup = { master: await masterInfo(name), defaultStyle };
    } else if (/^ppt\/(?:diagrams\/drawing\d*|tableStyles)\.xml$/i.test(name)) {
      markup = { master: fallback, defaultStyle };
    } else {
      continue;
    }
    const xml = await read(name);
    const patched = xml ? patchPart(xml, markup) : xml;
    if (patched !== xml) {
      zip.file(name, patched);
      changed = true;
    }
  }
  return changed ? toArrayBuffer(await zip.generateAsync({ type: 'uint8array' })) : data;
}

/** Markers in pptxtojson's HTML -> HTML; sets the vertical text flags of `el`. */
function fixHtml(source: string, el?: Record<string, unknown>): string {
  // pptxtojson writes a space of 20 % of a line as 20em.
  const html = source.replace(/(margin-(?:top|bottom):\s*)(\d+(?:\.\d+)?)em/g, (_m: string, name: string, pct: string) => `${name}${Math.round(Number(pct) * 1.2) / 100}em`);
  if (!/[\uE000-\uE009]/.test(html)) return html;
  if (el && html.includes(MARK.vert270)) {
    el.isVertical = true;
    el.vert270 = true;
  } else if (el && html.includes(MARK.vert)) {
    el.isVertical = true;
  }
  const css = (s: string): string => s.replace(/&nbsp;/g, ' ').replace(/["<>]/g, '');
  return html
    .replace(/[\uE006\uE007]/g, '')
    .replace(/\uE008([^\uE003]*)\uE003([^\uE009]*)\uE009/g, (_m: string, style: string, text: string) => `<span class="pptx-bullet" style="${css(style)}">${text}</span>`)
    .replace(/\uE002([^\uE003]*)\uE003/g, (_m: string, style: string) => `<span style="${css(style)}">`)
    .replace(/\uE004/g, '</span>')
    .replace(/\uE000/g, '<br>')
    .replace(/\uE001/g, '\t')
    .replace(MARK_RE, '');
}

/** fixHtml over every text of a parsed deck (shapes, text boxes, table cells; groups and diagrams recursively). */
function fixMarkup(parsed: ParsedDeck): ParsedDeck {
  const walk = (elements: unknown): void => {
    if (!Array.isArray(elements)) return;
    for (const el of elements as Array<Record<string, unknown>>) {
      if (!el || typeof el !== 'object') continue;
      if (typeof el.content === 'string') el.content = fixHtml(el.content, el);
      if (el.type === 'table' && Array.isArray(el.data)) {
        for (const row of el.data as unknown[]) {
          if (!Array.isArray(row)) continue;
          for (const cell of row as Array<Record<string, unknown>>) {
            if (!cell || typeof cell.text !== 'string') continue;
            let text = cell.text;
            const margin = new RegExp(`${MARK.cell}([\\d.,]*)${MARK.sep}`).exec(text);
            if (margin) {
              const [t, r, b, l] = margin[1].split(',').map(Number);
              if ([t, r, b, l].every((n) => Number.isFinite(n))) cell.margin = { t, r, b, l };
              text = text.replace(margin[0], '');
            }
            cell.text = fixHtml(text);
          }
        }
      }
      walk(el.elements);
    }
  };
  for (const slide of parsed.slides) {
    walk(slide.elements);
    walk(slide.layoutElements);
  }
  return parsed;
}

// ===== PUBLIC API =====

/**
 * Parses a .pptx file once into the deck outline and normalised slides for the read-only presentation view. Throws an
 * Error with a user-facing message when the file cannot be read.
 */
export async function renderPptx(data: Uint8Array): Promise<PptxDocument> {
  assertLooksLikePptx(data);

  let zip: JSZip;
  try {
    zip = await JSZip.loadAsync(data);
  } catch (err) {
    throw new Error(describeFailure(err), { cause: err });
  }
  const pkg = new PptxPackage(zip);
  await assertPresentationPackage(pkg);

  let outline: DeckOutline;
  let parsed: ParsedDeck;
  let missing: Set<string>;
  try {
    // The outline reads the parts as they are in the file; the repair then patches the zip for pptxtojson.
    outline = await new OutlineReader(pkg).read();
    const repaired = await repairPackage(zip, pkg, data);
    missing = repaired.missing;
    parsed = fixMarkup(await parseDeck(await patchMarkup(zip, repaired.data), PARSE_OPTIONS));
  } catch (err) {
    throw new Error(describeFailure(err), { cause: err });
  }
  try {
    return buildDocument(outline, parsed, missing);
  } catch (err) {
    throw new Error(describeFailure(err), { cause: err });
  }
}

// ===== EDIT ENGINE =====
//
// Editing of .pptx files (0.2.5). The engine keeps every XML part of the package as text; an edit replaces only the
// characters of the touched paragraph, shape or list entry, and `build` copies every other zip entry byte for byte (writeZip).
//  - A shape is addressed by its cNvPr id: pptxtojson gives its elements the same id, so a drawn element (without
//    `layout`) belongs to the shape with that id. Files with doubled or missing ids get computed ids (planShapeIds); the
//    first edit of such a slide writes them.
//  - A slide is addressed by its part name ('ppt/slides/slide3.xml'); names are never used twice in a session.
//  - Text is addressed by [paragraph, offset]; a line break counts 1, a field / equation counts 1 and is locked.
//  - Undo data = the replaced pieces of the changed parts.

// ----- types (shared with media/viewer.js) -----

/** [paragraph, offset in its text], 0-based. */
export type PptxTextPos = [number, number];

/** 'RRGGBB' or a theme colour name ('accent1' … 'accent6', 'tx1', 'tx2', 'bg1', 'bg2', 'hlink', 'folHlink'). */
export type PptxColor = string;

/** Text format to set. A missing field stays as it is; null = back to the inherited value. */
export interface PptxTextStyle {
  bold?: boolean | null;
  italic?: boolean | null;
  underline?: boolean | null;
  strike?: boolean | null;
  /** Points. */
  size?: number | null;
  font?: string | null;
  color?: PptxColor | null;
  highlight?: PptxColor | null;
  /** 1 = superscript, -1 = subscript, 0 = normal. */
  script?: 1 | 0 | -1 | null;
}

export type PptxBullet = 'none' | { char: string } | { number: string; start?: number };

export interface PptxParagraphStyle {
  align?: 'left' | 'center' | 'right' | 'justify' | null;
  /** 0-8. */
  level?: number;
  /** null = as the layout says. `number`: a DrawingML scheme ('arabicPeriod', 'alphaLcPeriod', 'romanUcPeriod', …). */
  bullet?: PptxBullet | null;
  /** Points. */
  before?: number | null;
  after?: number | null;
  /** Percent of a single line (100 = single). */
  lineSpacing?: number | null;
}

/** Where a text is: a shape, or one cell [row, column] of a table. */
export interface PptxTextTarget {
  slide: string;
  shape: string;
  cell?: [number, number];
}

export interface PptxGeometry {
  shape: string;
  /** Points; missing = unchanged. */
  x?: number;
  y?: number;
  w?: number;
  h?: number;
  /** Degrees. */
  rot?: number;
  flipH?: boolean;
  flipV?: boolean;
  /** A line: what its start / end is attached to; null = nothing. Missing: as it is, or loose when only the line is moved. */
  start?: PptxGlue | null;
  end?: PptxGlue | null;
}

/** A connection site: an index in PptxShapeInfo.sites of the shape. */
export interface PptxGlue {
  shape: string;
  site: number;
}

/** 'text' or a preset shape of DrawingML; the lines have names of their own. */
export type PptxNewShape =
  | 'text' | 'rect' | 'roundRect' | 'ellipse' | 'triangle' | 'rtTriangle' | 'diamond' | 'parallelogram' | 'trapezoid' | 'pentagon' | 'hexagon' | 'octagon'
  | 'plus' | 'heart' | 'cloud' | 'star5' | 'rightArrow' | 'leftArrow' | 'upArrow' | 'downArrow' | 'chevron' | 'homePlate'
  | 'wedgeRectCallout' | 'wedgeRoundRectCallout' | 'wedgeEllipseCallout'
  | 'line' | 'arrow' | 'doubleArrow' | 'elbow' | 'curve';

/** DrawingML line patterns. */
export type PptxDash = 'solid' | 'sysDot' | 'sysDash' | 'dash' | 'dashDot' | 'lgDash' | 'lgDashDotDot';
export type PptxLineEnd = 'none' | 'triangle' | 'arrow' | 'stealth' | 'diamond' | 'oval';
export type PptxShadow = 'none' | 'bottomRight' | 'bottom' | 'bottomLeft' | 'center';

/** Where a link leads: a web or mail address, a slide of this presentation, or a step in the show. */
export type PptxLink = { url: string } | { slide: string } | { jump: PptxJump };
export type PptxJump = 'next' | 'previous' | 'first' | 'last' | 'end';
/** `other`: a link of a kind FileStudio does not make (a file, a macro, …), as the file writes it. */
export type PptxLinkInfo = PptxLink | { other: string };

export type PptxChartType = 'column' | 'columnStacked' | 'bar' | 'barStacked' | 'line' | 'area' | 'areaStacked' | 'pie' | 'doughnut';

export interface PptxChartData {
  categories: string[];
  /** One value per category; null = an empty cell. */
  series: Array<{ name: string; values: Array<number | null> }>;
}

/** Answer of the read {kind:'chart', slide, shape}. */
export interface PptxChartView {
  /** null = no title. */
  title: string | null;
  /** null = a kind that is not in the list. */
  type: PptxChartType | null;
  data: PptxChartData;
  /** Why the type or the data cannot be changed here. */
  typeLocked?: string;
  dataLocked?: string;
}

export type PptxAnchor = 'top' | 'middle' | 'bottom';

/** Cells of a table: first row, first column, last row, last column. A merged cell that is touched counts as a whole. */
export type PptxCellRange = [number, number, number, number];

/** What is cut off a picture on each side, as a part of its own size (0.25 = a quarter). */
export interface PptxCrop {
  l: number;
  t: number;
  r: number;
  b: number;
}

/** `was`: the whole text the positions belong to. When the text is another one by now (undo, another panel), they move with it. */
interface PptxBasedOn {
  was?: string;
}

export type PptxEditOp =
  /** Replaces the text between two positions. '\n' = new paragraph, '\v' = line break. `style`: format of the new text. */
  | ({ kind: 'text'; from: PptxTextPos; to: PptxTextPos; text: string; style?: PptxTextStyle } & PptxTextTarget & PptxBasedOn)
  /** Typed before the page knew the text: behind it, or in its place. */
  | ({ kind: 'text'; at: 'end' | 'all'; text: string } & PptxTextTarget)
  /** Without from / to: the whole text. `clear`: removes the direct format first. */
  | ({ kind: 'format'; from?: PptxTextPos; to?: PptxTextPos; style: PptxTextStyle; clear?: boolean } & PptxTextTarget & PptxBasedOn)
  /** Paragraphs from..to (inclusive); without: all. */
  | ({ kind: 'paragraph'; from?: number; to?: number; style: PptxParagraphStyle } & PptxTextTarget & PptxBasedOn)
  /** Without from / to: a link on the object itself. `text`: takes the place of from..to first. null = no link. */
  | ({ kind: 'link'; from?: PptxTextPos; to?: PptxTextPos; text?: string; link: PptxLink | null } & PptxTextTarget & PptxBasedOn)
  /** The whole speaker notes as plain text ('\n' = paragraph, '\v' = line break; U+FFFC = a locked piece that must stay). */
  | ({ kind: 'notes'; slide: string; text: string } & PptxBasedOn)
  | { kind: 'commentAdd'; slide: string; text: string; author: string }
  | { kind: 'commentReply'; slide: string; comment: string; text: string; author: string }
  | { kind: 'commentEdit'; slide: string; comment: string; text: string }
  /** A comment goes with its answers. */
  | { kind: 'commentDelete'; slide: string; comment: string }
  /** A new slide after `after` (null = first), with a layout of the deck (missing: a content layout like the slide before). */
  | { kind: 'slideAdd'; after: string | null; layout?: string }
  | { kind: 'slideDuplicate'; slides: string[] }
  /**
   * Slides of the presentation read last with {kind:'source', id}, after `after` (null = first). `keepLook`: with their own layout,
   * master and theme; else with the layout of the same kind here (a slide without one keeps its look).
   */
  | { kind: 'slideImport'; source: string; slides: string[]; after: string | null; keepLook: boolean }
  | { kind: 'slideDelete'; slides: string[] }
  /** Moves the slides (kept in deck order) so that they stand before the slide `before` (null = at the end). `section`: into this one; else that of the slide before them. */
  | { kind: 'slideMove'; slides: string[]; before: string | null; section?: string }
  /** A new section from the slide `from` to the end of its section. The first one of a deck: the slides before it get a section too. */
  | { kind: 'sectionAdd'; from: string; name: string }
  | { kind: 'sectionRename'; section: string; name: string }
  /** Moves a section with its slides before another one (null = to the end). */
  | { kind: 'sectionMove'; section: string; before: string | null }
  /** null = all sections. `slides`: with its slides; else they go to the section before it (or behind it). */
  | { kind: 'sectionDelete'; section: string | null; slides: boolean }
  | { kind: 'slideHide'; slides: string[]; hidden: boolean }
  /** Points. `scale`: everything gets as much larger or smaller as the slide; else it keeps its size. Both ways it stands in the middle. */
  | { kind: 'slideSize'; width: number; height: number; scale: boolean }
  /** null = the background of the layout. */
  | { kind: 'slideBackground'; slides: string[]; color: PptxColor | null }
  | { kind: 'geometry'; slide: string; items: PptxGeometry[] }
  | { kind: 'shapeDelete'; slide: string; shapes: string[] }
  | { kind: 'shapeDuplicate'; slide: string; shapes: string[]; dx: number; dy: number }
  | { kind: 'shapeOrder'; slide: string; shapes: string[]; to: 'front' | 'back' | 'forward' | 'backward' }
  | { kind: 'shapeInsert'; slide: string; type: PptxNewShape; x: number; y: number; w: number; h: number; flipH?: boolean; flipV?: boolean; text?: string; start?: PptxGlue; end?: PptxGlue }
  | { kind: 'pictureInsert'; slide: string; data: Uint8Array; x: number; y: number; w: number; h: number; alt?: string }
  /** The new picture is centred in the old frame with its own proportions. */
  | { kind: 'pictureReplace'; slide: string; shape: string; data: Uint8Array }
  | { kind: 'altText'; slide: string; shape: string; text: string }
  /** 'none' = no fill / no line; null = back to the inherited one; width in points. */
  | { kind: 'shapeStyle'; slide: string; shapes: string[]; fill?: PptxColor | null; line?: PptxColor | null; lineWidth?: number; dash?: PptxDash; startEnd?: PptxLineEnd; tailEnd?: PptxLineEnd; shadow?: PptxShadow;
      /** Percent (0 = nothing shows through). `transparency`: of the fill, or of a picture. */
      transparency?: number; lineTransparency?: number }
  /** A new empty table in PowerPoint's usual style. */
  | { kind: 'tableCreate'; slide: string; rows: number; columns: number; x: number; y: number; w: number; h: number }
  /** Inserts one row / column before the index `at` (at = count: at the end), or deletes `count` from `at`. */
  | { kind: 'tableInsert'; slide: string; shape: string; what: 'row' | 'column'; at: number }
  | { kind: 'tableDelete'; slide: string; shape: string; what: 'row' | 'column'; at: number; count: number }
  /** One cell of all the cells; their texts are put together in it. */
  | { kind: 'tableMerge'; slide: string; shape: string; range: PptxCellRange }
  /** A merged cell becomes the cells it was made of (`into` does not matter); another cell becomes two. */
  | { kind: 'tableSplit'; slide: string; shape: string; cell: [number, number]; into: 'rows' | 'columns' }
  /** fill: 'none' = no fill, null = back to the table style. */
  | { kind: 'cellStyle'; slide: string; shape: string; range: PptxCellRange; fill?: PptxColor | null; anchor?: PptxAnchor }
  /** Where the text stands in its shape. */
  | { kind: 'textAnchor'; slide: string; shapes: string[]; anchor: PptxAnchor }
  /** The objects that were copied with the read {kind:'copy', clip}; dx, dy: points beside the old place. */
  | { kind: 'shapePaste'; slide: string; clip: string; dx: number; dy: number }
  | { kind: 'shapeGroup'; slide: string; shapes: string[] }
  | { kind: 'shapeUngroup'; slide: string; shapes: string[] }
  /** The picture keeps its size and place, only its edges move. A missing side stays; null = the whole picture. */
  | { kind: 'pictureCrop'; slide: string; shape: string; crop: Partial<PptxCrop> | null }
  /** A chart: what is missing stays. title null = no title. */
  | { kind: 'chartEdit'; slide: string; shape: string; title?: string | null; type?: PptxChartType; data?: PptxChartData }
  /** Every match in the deck in one step. */
  | { kind: 'replaceAll'; query: PptxFindQuery; text: string };

export interface PptxFindQuery {
  text: string;
  matchCase?: boolean;
  wholeWord?: boolean;
  /** Search the speaker notes too. */
  notes?: boolean;
}

export interface PptxFindMatch {
  slide: string;
  /** Missing: in the speaker notes. */
  shape?: string;
  cell?: [number, number];
  paragraph: number;
  start: number;
  end: number;
}

export interface PptxEditSlide {
  /** Part name, stable in the session. */
  id: string;
  title: string;
  hidden: boolean;
  hasNotes: boolean;
  /** Number of comments and answers, when there are some. */
  comments?: number;
  layout: string;
  /** Why the content of this slide cannot be edited (it can still be moved, hidden and deleted). */
  locked?: string;
}

export interface PptxEditModel {
  /** Points. */
  width: number;
  height: number;
  slides: PptxEditSlide[];
  sections: PptxSection[];
  layouts: Array<{ id: string; name: string; type: string }>;
  /** Theme colours of the first master by name (RRGGBB), for the colour picker. */
  themeColors: Record<string, string>;
  fonts: string[];
}

/** Answer of the read {kind:'source', id, data}: another presentation, to take slides from. */
export interface PptxSourceView {
  id: string;
  /** Points. */
  width: number;
  height: number;
  /** `own`: this presentation has no layout for it, so it always keeps its look. */
  slides: Array<{ id: string; title: string; hidden: boolean; own: boolean; locked?: string }>;
}

export interface PptxEditChange {
  /** The size of the slides in points, when it changed. */
  size?: { width: number; height: number };
  /** The layouts, when they changed. */
  layouts?: PptxEditModel['layouts'];
  /** The whole slide list, when it (or a title, hidden or notes flag) changed. */
  slides?: PptxEditSlide[];
  /** The sections, when they changed. */
  sections?: PptxSection[];
  /** Slides that look different now: read them again ({kind:'slide'}). */
  touched: string[];
  /** Slides whose speaker notes changed. */
  notes: string[];
  /** Slides whose comments changed. */
  comments?: string[];
  /** Shapes the action was about (new shapes of an insert / duplicate): what to select. */
  select?: { slide: string; shapes: string[] };
}

export interface PptxShapeInfo {
  id: string;
  /** The group it is in. */
  parent?: string;
  kind: 'shape' | 'line' | 'picture' | 'table' | 'chart' | 'group' | 'object';
  name: string;
  alt: string;
  /** Placeholder type ('title', 'body', 'obj', 'pic', …). */
  placeholder?: string;
  /** Points on the slide (also in a group), not rotated; missing when the file gives none. */
  x?: number;
  y?: number;
  w?: number;
  h?: number;
  rot?: number;
  flipH?: boolean;
  flipV?: boolean;
  /** Has a text that can be edited (a table: see `rows` / `columns` and the cells). */
  text: boolean;
  /** move, resize, rotate, delete, duplicate, order. */
  arrange: boolean;
  /** An object in a group: move, resize, rotate. */
  move?: boolean;
  /** fill and line. */
  style: boolean;
  rows?: number;
  columns?: number;
  /** Own fill / line colour of the shape, 'none', or missing (inherited or not a plain colour). */
  fill?: PptxColor;
  line?: PptxColor;
  lineWidth?: number;
  dash?: string;
  /** Arrow heads at the start and the end of a line; missing: it is not a line. */
  ends?: [string, string];
  /** Where a line can be attached: places in the unturned box, 0 to 1. */
  sites?: ReadonlyArray<readonly [number, number]>;
  /** A line: the shapes its ends are attached to. */
  start?: string;
  end?: string;
  /** Percent; missing: not known (taken from the theme). */
  transparency?: number;
  lineTransparency?: number;
  /** 'other': a shadow FileStudio does not make. */
  shadow?: PptxShadow | 'other';
  /** The object can have a link (`link`: the one it has). */
  canLink?: boolean;
  link?: PptxLinkInfo;
  /** A picture that can be cropped: what is cut off now. */
  crop?: PptxCrop;
  /** Why something is locked (text for the user). */
  locked?: string;
}

/** A piece of a paragraph with its effective (inherited) format. */
export interface PptxTextRun {
  text: string;
  /** 'break': '\v'. 'locked': a field or an equation, `text` is U+FFFC and `shown` what it shows. */
  type: 'text' | 'break' | 'locked';
  shown?: string;
  bold: boolean;
  italic: boolean;
  underline: boolean;
  strike: boolean;
  script: 1 | 0 | -1;
  size?: number;
  font?: string;
  /** RRGGBB. */
  color?: string;
  highlight?: string;
  link?: boolean;
}

export interface PptxTextParagraph {
  text: string;
  runs: PptxTextRun[];
  /** Format of text typed into the empty paragraph. */
  end: Omit<PptxTextRun, 'text' | 'type'>;
  align: 'left' | 'center' | 'right' | 'justify';
  level: number;
  bullet: PptxBullet;
}

/** Answer of the read {kind:'slide', slide, known?: string[]}. */
export interface PptxEditSlideView {
  id: string;
  /** Same shape as the `slide` message; `elements[].id` of elements without `layout` = PptxShapeInfo.id. */
  slide: PptxSlide;
  /** Document (drawing) order, children after their group. */
  shapes: PptxShapeInfo[];
}

// ----- xml with offsets -----

interface XNode {
  name: string;
  /** Offsets in the part: '<' of the start tag, after its '>', '<' of the end tag, after its '>'. */
  start: number;
  openEnd: number;
  closeStart: number;
  end: number;
  kids: XNode[];
  parent?: XNode;
}

const XML_NAME_RE = /[A-Za-z_][\w.\-]*(?::[A-Za-z_][\w.\-]*)?/y;
const MAX_XML_DEPTH = 256;

/** Strict enough to be safe for splicing: every tag closed and nested, no DTD, quotes balanced. Throws otherwise. */
function parseXmlTree(xml: string): XNode {
  const fail = (at: number): never => {
    throw new Error(`the XML is damaged near character ${at}`);
  };
  let root: XNode | undefined;
  let open: XNode | undefined;
  let depth = 0;
  let i = 0;
  for (;;) {
    const lt = xml.indexOf('<', i);
    if (!open && /[^\s\ufeff]/.test(xml.slice(i, lt < 0 ? undefined : lt))) fail(i);
    if (lt < 0) break;
    const c = xml.charCodeAt(lt + 1);
    if (c === 0x21 || c === 0x3f) {
      const end = xml.startsWith('<!--', lt) ? '-->' : c === 0x3f ? '?>' : open && xml.startsWith('<![CDATA[', lt) ? ']]>' : fail(lt);
      const at = xml.indexOf(end, lt + 2);
      if (at < 0) fail(lt);
      i = at + end.length;
      continue;
    }
    XML_NAME_RE.lastIndex = c === 0x2f ? lt + 2 : lt + 1;
    const name = XML_NAME_RE.exec(xml)?.[0] ?? fail(lt);
    let p = XML_NAME_RE.lastIndex;
    if (c === 0x2f) {
      while (/\s/.test(xml[p] ?? '')) p++;
      if (xml[p] !== '>' || !open || open.name !== name) fail(lt);
      open!.closeStart = lt;
      open!.end = p + 1;
      open = open!.parent;
      depth--;
      i = p + 1;
      continue;
    }
    for (;;) {
      const ch = xml.charCodeAt(p);
      if (ch === 0x3e) break;
      if (ch === 0x22 || ch === 0x27) {
        p = xml.indexOf(xml[p], p + 1);
        if (p < 0) fail(lt);
      } else if (ch === 0x3c || Number.isNaN(ch)) fail(lt);
      p++;
    }
    const end = p + 1;
    const node: XNode = { name, start: lt, openEnd: end, closeStart: end, end, kids: [], parent: open };
    if (open) open.kids.push(node);
    else if (root) fail(lt);
    else root = node;
    if (xml.charCodeAt(p - 1) !== 0x2f) {
      if (++depth > MAX_XML_DEPTH) fail(lt);
      open = node;
    }
    i = end;
  }
  if (open || !root) fail(xml.length);
  return root!;
}

const kid = (node: XNode | undefined, name: string): XNode | undefined => node?.kids.find((k) => k.name === name);
const path = (node: XNode | undefined, ...names: string[]): XNode | undefined => names.reduce<XNode | undefined>((n, name) => kid(n, name), node);
const isSelfClosed = (node: XNode): boolean => node.openEnd === node.end;
const src = (xml: string, node: XNode | undefined): string => (node ? xml.slice(node.start, node.end) : '');
/** The text in an element without children; another program can write it as CDATA. */
const textIn = (xml: string, node: XNode): string =>
  xml.slice(node.openEnd, node.closeStart).split(/<!\[CDATA\[([\s\S]*?)\]\]>/).map((t, i) => (i % 2 ? t : decodeXml(t.replace(/<!--[\s\S]*?-->/g, '')))).join('');
const attrsAt = (xml: string, node: XNode | undefined): Record<string, string> => (node ? attrsOf(xml.slice(node.start, node.openEnd)) : {});

function* walkNodes(node: XNode): Generator<XNode> {
  yield node;
  for (const k of node.kids) yield* walkNodes(k);
}

interface Splice {
  start: number;
  end: number;
  text: string;
}

/** Applies non-overlapping replacements (inserts at the same place keep their order). */
function splice(xml: string, edits: readonly Splice[]): string {
  const sorted = edits.map((e, i) => ({ e, i })).sort((a, b) => a.e.start - b.e.start || a.e.end - b.e.end || a.i - b.i);
  let out = '';
  let at = 0;
  for (const { e } of sorted) {
    if (e.start < at) throw new Error('overlapping edits');
    out += xml.slice(at, e.start) + e.text;
    at = e.end;
  }
  return out + xml.slice(at);
}

/** Replacement that puts `text` inside `node` before its child `before` (missing: as the last child). */
function insertInto(xml: string, node: XNode, text: string, before?: XNode): Splice {
  if (!isSelfClosed(node)) {
    const at = before ? before.start : node.closeStart;
    return { start: at, end: at, text };
  }
  return { start: node.start, end: node.end, text: `${openTagBody(xml.slice(node.start, node.end))}>${text}</${node.name}>` };
}

/** A start tag without its end ('>' or '/>') and the spaces before it. Not a regex: that is slow on a long run of spaces. */
const openTagBody = (tag: string): string => tag.slice(0, tag.endsWith('/>') ? -2 : -1).trimEnd();

/** XML 1.0 text; characters XML cannot hold never get here (checked in parse). */
const escText = (s: string): string => s.replace(/[&<>\r]/g, (c) => (c === '&' ? '&amp;' : c === '<' ? '&lt;' : c === '>' ? '&gt;' : '&#13;'));
const escAttr = (s: string): string => escText(s).replace(/"/g, '&quot;').replace(/\n/g, '&#10;').replace(/\t/g, '&#9;');

/** A start tag (`<a …>` or `<a …/>`) with attributes set or (null) removed; the others stay as written. */
function withAttrs(tag: string, set: Record<string, string | number | null | undefined>): string {
  const left = new Map(Object.entries(set).filter(([, value]) => value !== undefined));
  let out = tag.replace(/(?<!\s)\s+([\w.:-]+)\s*=\s*(?:"[^"]*"|'[^']*')/g, (all: string, name: string) => {
    const value = left.get(name);
    if (value === undefined) return all;
    left.delete(name);
    return value === null ? '' : ` ${name}="${escAttr(String(value))}"`;
  });
  for (const [name, value] of left) {
    if (value !== null) out = `${openTagBody(out)} ${name}="${escAttr(String(value))}"${out.endsWith('/>') ? '/>' : '>'}`;
  }
  return out;
}

/** A small element taken apart to change its attributes and children (rPr, pPr, spPr, ln). */
class XEl {
  open: string;
  readonly name: string;
  readonly kids: Array<{ name: string; xml: string }>;

  constructor(xml: string) {
    const root = parseXmlTree(xml);
    this.name = root.name;
    this.open = xml.slice(root.start, root.openEnd);
    this.kids = root.kids.map((k) => ({ name: k.name, xml: src(xml, k) }));
  }

  attrs(set: Record<string, string | number | null | undefined>): this {
    this.open = withAttrs(this.open, set);
    return this;
  }

  get(...names: string[]): string | undefined {
    return this.kids.find((k) => names.includes(k.name))?.xml;
  }

  remove(...names: string[]): this {
    for (let i = this.kids.length - 1; i >= 0; i--) if (names.includes(this.kids[i].name)) this.kids.splice(i, 1);
    return this;
  }

  /** Adds a child at its place in the schema `order` (after every child whose name comes before it). */
  add(xml: string, order: readonly string[]): this {
    const name = /^<([^\s/>]+)/.exec(xml)![1];
    const rank = order.indexOf(name);
    let at = this.kids.length;
    while (at > 0) {
      const other = order.indexOf(this.kids[at - 1].name);
      if (other >= 0 && other <= rank) break;
      at--;
    }
    this.kids.splice(at, 0, { name, xml });
    return this;
  }

  toString(): string {
    const start = openTagBody(this.open);
    const body = this.kids.map((k) => k.xml).join('');
    return body ? `${start}>${body}</${this.name}>` : `${start}/>`;
  }
}

/** Children of a:rPr, a:pPr, p:spPr and a:ln in schema order. */
const FILLS = ['a:noFill', 'a:solidFill', 'a:gradFill', 'a:blipFill', 'a:pattFill', 'a:grpFill'];
const RPR_ORDER = ['a:ln', ...FILLS, 'a:effectLst', 'a:effectDag', 'a:highlight', 'a:uLnTx', 'a:uLn', 'a:uFillTx', 'a:uFill', 'a:latin', 'a:ea', 'a:cs', 'a:sym', 'a:hlinkClick', 'a:hlinkMouseOver', 'a:rtl', 'a:extLst'];
const BULLET_KIDS = ['a:buClrTx', 'a:buClr', 'a:buSzTx', 'a:buSzPct', 'a:buSzPts', 'a:buFontTx', 'a:buFont', 'a:buNone', 'a:buAutoNum', 'a:buChar', 'a:buBlip'];
const PPR_ORDER = ['a:lnSpc', 'a:spcBef', 'a:spcAft', ...BULLET_KIDS, 'a:tabLst', 'a:defRPr', 'a:extLst'];
const SPPR_ORDER = ['a:xfrm', 'a:custGeom', 'a:prstGeom', ...FILLS, 'a:ln', 'a:effectLst', 'a:effectDag', 'a:scene3d', 'a:sp3d', 'a:extLst'];
const TCPR_ORDER = ['a:lnL', 'a:lnR', 'a:lnT', 'a:lnB', 'a:lnTlToBr', 'a:lnBlToTr', 'a:cell3D', ...FILLS, 'a:headers', 'a:extLst'];
const BODYPR_ORDER = ['a:prstTxWarp', 'a:noAutofit', 'a:normAutofit', 'a:spAutoFit', 'a:scene3d', 'a:sp3d', 'a:flatTx', 'a:extLst'];
const LN_ORDER = [...FILLS, 'a:prstDash', 'a:custDash', 'a:round', 'a:bevel', 'a:miter', 'a:headEnd', 'a:tailEnd', 'a:extLst'];

const colorXml = (color: PptxColor): string => (/^[0-9A-F]{6}$/i.test(color) ? `<a:srgbClr val="${color.toUpperCase()}"/>` : `<a:schemeClr val="${color}"/>`);
const solidFill = (color: PptxColor): string => `<a:solidFill>${colorXml(color)}</a:solidFill>`;
/** The colour of a solidFill / highlight that is one plain colour (no tint, …; its transparency does not count). */
const plainColor = (xml: string | undefined): PptxColor | undefined => {
  const m = xml && /^<a:(?:solidFill|highlight)\s*>\s*<a:(?:srgbClr|schemeClr)\s+val="(\w+)"\s*(?:\/>|>\s*(?:<a:alpha\s+val="\d+"\s*\/>)?\s*<\/a:\w+>)\s*<\/a:(?:solidFill|highlight)>$/.exec(xml);
  return m ? m[1] : undefined;
};

// ----- lines, transparency, shadow -----

/** The colours of a solidFill or gradFill element, with where they are. */
const colorsOf = (fill: XNode): XNode[] => (fill.name === 'a:solidFill' ? fill.kids : (kid(fill, 'a:gsLst')?.kids ?? []).flatMap((gs) => gs.kids)).filter((k) => /^a:\w+Clr$/.test(k.name));

/** `fill` (a:solidFill or a:gradFill) with all its colours that much transparent. */
function withTransparency(fill: string, percent: number): string {
  return splice(fill, colorsOf(parseXmlTree(fill)).map((node) => {
    const el = new XEl(src(fill, node)).remove('a:alpha', 'a:alphaMod', 'a:alphaOff');
    if (percent > 0) el.kids.push({ name: 'a:alpha', xml: `<a:alpha val="${Math.round((100 - percent) * 1000)}"/>` });
    return { start: node.start, end: node.end, text: el.toString() };
  }));
}

function transparencyOf(fill: string | undefined): number | undefined {
  const color = fill && colorsOf(parseXmlTree(fill))[0];
  if (!color) return undefined;
  const alpha = kid(color, 'a:alpha');
  return alpha ? Math.round(100 - Number(attrsAt(fill, alpha).val) / 1000) : 0;
}

const SHADOW_KINDS = ['a:innerShdw', 'a:outerShdw', 'a:prstShdw'];
const EFFECT_ORDER = ['a:blur', 'a:fillOverlay', 'a:glow', ...SHADOW_KINDS, 'a:reflection', 'a:softEdge'];
const SHADOWS: Record<Exclude<PptxShadow, 'none'>, string> = {
  bottomRight: 'blurRad="50800" dist="38100" dir="2700000" algn="tl"',
  bottom: 'blurRad="50800" dist="38100" dir="5400000" algn="t"',
  bottomLeft: 'blurRad="50800" dist="38100" dir="8100000" algn="tr"',
  center: 'blurRad="63500" sx="102000" sy="102000" algn="ctr"',
};
const shadowXml = (shadow: Exclude<PptxShadow, 'none'>): string => `<a:outerShdw ${SHADOWS[shadow]} rotWithShape="0"><a:prstClr val="black"><a:alpha val="40000"/></a:prstClr></a:outerShdw>`;
const LINE_PRESETS = /^(?:line|straightConnector1|(?:bent|curved)Connector[2-5]|arc)$/;

/** Dash, arrow heads, transparency and shadow of an object, for the menus. */
function readLook(xml: string, node: XNode): Pick<PptxShapeInfo, 'dash' | 'ends' | 'transparency' | 'lineTransparency' | 'shadow'> {
  const spPr = kid(node, 'p:spPr')!;
  const ln = kid(spPr, 'a:ln');
  const own = (owner: XNode | undefined): string | undefined => src(xml, kid(owner, 'a:solidFill') ?? kid(owner, 'a:gradFill')) || undefined;
  const end = (name: string): string => attrsAt(xml, kid(ln, name)).type ?? 'none';
  const effects = kid(spPr, 'a:effectLst');
  const shadow = effects?.kids.find((k) => SHADOW_KINDS.includes(k.name));
  const known = (Object.keys(SHADOWS) as Array<keyof typeof SHADOWS>).find((k) => shadow && src(xml, shadow) === shadowXml(k));
  const alpha = Number(attrsAt(xml, path(node, 'p:blipFill', 'a:blip', 'a:alphaModFix')).amt ?? 100000);
  return defined({
    dash: kid(ln, 'a:custDash') ? 'custom' : attrsAt(xml, kid(ln, 'a:prstDash')).val ?? 'solid',
    ends: isLine(xml, node) ? [end('a:headEnd'), end('a:tailEnd')] : undefined,
    transparency: node.name === 'p:pic' ? Math.round(100 - alpha / 1000) : transparencyOf(own(spPr)),
    lineTransparency: transparencyOf(own(ln)),
    shadow: shadow ? known ?? 'other' : effects ? 'none' : undefined,
  });
}

const isLine = (xml: string, node: XNode): boolean => node.name === 'p:cxnSp' || (node.name === 'p:sp' && LINE_PRESETS.test(attrsAt(xml, path(node, 'p:spPr', 'a:prstGeom')).prst ?? ''));

// ----- the package while it is edited -----

type PartData = string | Uint8Array;

/** One changed part of a step: a replaced piece of text, or the whole part when it is new, gone or binary (undefined = as in the file). */
type PartEdit =
  | { name: string; at: number; from: string; to: string }
  | { name: string; before: PartData | null | undefined; after: PartData | null | undefined };

interface PptxUndo {
  parts: PartEdit[];
  select?: { slide: string; shapes: string[] };
}

const PRESENTATION = 'ppt/presentation.xml';
const CONTENT_TYPES = '[Content_Types].xml';
const VIEW_PROPS = 'ppt/viewprops.xml'; // lower case
const PML_TYPE = 'application/vnd.openxmlformats-officedocument.presentationml.';
const XML_HEAD = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\r\n';
const PACKAGE_RELS_NS = 'http://schemas.openxmlformats.org/package/2006/relationships';
const PML_NAMESPACES: Record<string, string> = {
  a: 'http://schemas.openxmlformats.org/drawingml/2006/main',
  r: REL_NS,
  p: 'http://schemas.openxmlformats.org/presentationml/2006/main',
};
const PML_ROOT_ATTRS = Object.entries(PML_NAMESPACES).map(([prefix, uri]) => `xmlns:${prefix}="${uri}"`).join(' ');
/** Unpacked XML of a deck that may be edited (the engine keeps it in memory). */
const MAX_DECK_XML = 256 * 1024 * 1024;

const blocked = (reason: string): EngineRefusal => new EngineRefusal('blocked', reason);
const relsOf = (part: string): string => {
  const slash = part.lastIndexOf('/');
  return `${part.slice(0, slash + 1)}_rels/${part.slice(slash + 1)}.rels`;
};
/** Relative target from the part `from` to the part `to` ('../media/image1.png'). */
function relativeTarget(from: string, to: string): string {
  const a = from.split('/').slice(0, -1);
  const b = to.split('/');
  let same = 0;
  while (same < a.length && same < b.length - 1 && a[same] === b[same]) same++;
  return [...a.slice(same).map(() => '..'), ...b.slice(same)].map((s) => encodeURI(s)).join('/');
}

/** A copy that does not keep the (large) string it was cut from alive. */
const ownCopy = (s: string): string => Buffer.from(s, 'utf16le').toString('utf16le');

/** The smallest replaced piece between two versions of a part. */
function textDiff(name: string, before: string, after: string): PartEdit {
  const max = Math.min(before.length, after.length);
  let at = 0;
  while (at < max && before.charCodeAt(at) === after.charCodeAt(at)) at++;
  let tail = 0;
  while (tail < max - at && before.charCodeAt(before.length - 1 - tail) === after.charCodeAt(after.length - 1 - tail)) tail++;
  return { name, at, from: ownCopy(before.slice(at, before.length - tail)), to: ownCopy(after.slice(at, after.length - tail)) };
}

const isTextPart = (name: string): boolean => /\.(?:xml|rels)$/i.test(name);

/** The parts of the package: the file as it was opened plus the changed, added and removed parts. */
class DeckParts {
  /** Changed parts by lower-case name (null = removed). Values are never modified, so a copy of the map is a snapshot. */
  readonly over = new Map<string, { name: string; data: PartData | null }>();
  /** Lower-case names used in this session (a deleted part's name is not used again). */
  private readonly used = new Set<string>();
  private readonly trees = new Map<string, { xml: string; root: XNode }>();

  constructor(
    readonly zip: ZipPackage,
    /** Text of every XML part (undefined: not UTF-8, so not editable). */
    readonly baseTexts: ReadonlyMap<string, string>,
  ) {
    for (const entry of zip.entries) this.used.add(entry.name.toLowerCase());
  }

  has(name: string): boolean {
    const changed = this.over.get(name.toLowerCase());
    return changed ? changed.data !== null : this.zip.get(name) !== undefined;
  }

  /** Name as it is written in the package. */
  realName(name: string): string {
    return this.over.get(name.toLowerCase())?.name ?? this.zip.get(name)?.name ?? name;
  }

  names(): string[] {
    const out = this.zip.entries.filter((e) => !e.name.endsWith('/') && !this.over.has(e.name.toLowerCase())).map((e) => e.name);
    for (const { name, data } of this.over.values()) if (data !== null) out.push(name);
    return out;
  }

  text(name: string): string | undefined {
    const changed = this.over.get(name.toLowerCase());
    if (changed) return typeof changed.data === 'string' ? changed.data : undefined;
    return this.baseTexts.get(name.toLowerCase());
  }

  async bytes(name: string): Promise<Uint8Array | undefined> {
    const changed = this.over.get(name.toLowerCase());
    if (changed) return typeof changed.data === 'string' ? Buffer.from(changed.data, 'utf8') : (changed.data ?? undefined);
    const entry = this.zip.get(name);
    return entry && readEntry(this.zip, entry);
  }

  set(name: string, data: PartData | null): void {
    const key = name.toLowerCase();
    const inBase = this.zip.get(name);
    this.used.add(key);
    this.trees.delete(key);
    if (data === null ? !inBase : inBase !== undefined && typeof data === 'string' && this.baseTexts.get(key) === data) this.over.delete(key);
    else this.over.set(key, { name: inBase?.name ?? name, data });
  }

  /** Parsed part (cached while its text stays the same). */
  tree(name: string): XNode {
    const key = name.toLowerCase();
    const xml = this.text(name);
    if (xml === undefined) throw new Error(`the part ${name} is missing`);
    let hit = this.trees.get(key);
    if (hit?.xml !== xml) {
      hit = { xml, root: parseXmlTree(xml) };
      if (this.trees.size >= 32) this.trees.delete(this.trees.keys().next().value!);
      this.trees.set(key, hit);
    }
    return hit!.root;
  }

  /** The next free name like `name` ('ppt/slides/slide3.xml' -> 'ppt/slides/slide12.xml'). */
  freshName(name: string, ext?: string): string {
    const m = /^(.*?)(\d*)(\.[^./]+)?$/.exec(name)!;
    const stem = m[1];
    const suffix = ext ?? m[3] ?? '';
    // Numbers of the same family whatever their extension: image5.png and image5.jpg do not meet.
    let max = 0;
    const lower = stem.toLowerCase();
    for (const used of this.used) {
      if (!used.startsWith(lower)) continue;
      const n = /^(\d+)(?:\.[^./]+)?$/.exec(used.slice(lower.length));
      if (n && n[1].length < 10) max = Math.max(max, Number(n[1]));
    }
    return `${stem}${max + 1}${suffix}`;
  }

  rels(part: string): Relationship[] {
    const xml = this.text(relsOf(part));
    return xml ? readRels(part, xml) : [];
  }

  /** Real name of the first internal target of `type`. */
  relTarget(part: string, type: string): string | undefined {
    const rel = this.rels(part).find((r) => r.type === type && !r.external);
    return rel && this.has(rel.target) ? this.realName(rel.target) : undefined;
  }

  /** Adds a relationship and returns its id. `external`: the target is an address, not a part. */
  addRel(part: string, type: string, target: string, external = false): string {
    const name = relsOf(part);
    const xml = this.text(name) ?? `${XML_HEAD}<Relationships xmlns="${PACKAGE_RELS_NS}"></Relationships>`;
    const root = parseXmlTree(xml);
    let n = 0;
    for (const m of xml.matchAll(/\bId\s*=\s*["']rId(\d{1,9})["']/g)) n = Math.max(n, Number(m[1]));
    const id = `rId${n + 1}`;
    const rel = `<Relationship Id="${id}" Type="${type.includes(':') ? type : `${REL_NS}/${type}`}" Target="${escAttr(external ? target : relativeTarget(part, target))}"${external ? ' TargetMode="External"' : ''}/>`;
    this.set(name, splice(xml, [insertInto(xml, root, rel)]));
    return id;
  }

  /** Removes relationships by id. */
  removeRels(part: string, ids: ReadonlySet<string>): void {
    const name = relsOf(part);
    const xml = this.text(name);
    if (!xml || ids.size === 0) return;
    const gone = parseXmlTree(xml).kids.filter((k) => ids.has(attrsAt(xml, k).Id ?? ''));
    if (gone.length > 0) this.set(name, splice(xml, gone.map((k) => ({ start: k.start, end: k.end, text: '' }))));
  }

  contentType(name: string): string | undefined {
    const xml = this.text(CONTENT_TYPES)!;
    const want = `/${name}`.toLowerCase();
    let byExt: string | undefined;
    const ext = /\.([^./]+)$/.exec(name)?.[1].toLowerCase();
    for (const node of this.tree(CONTENT_TYPES).kids) {
      const a = attrsAt(xml, node);
      if (/(?:^|:)Override$/.test(node.name) && a.PartName?.toLowerCase() === want) return a.ContentType;
      if (/(?:^|:)Default$/.test(node.name) && a.Extension?.toLowerCase() === ext) byExt = a.ContentType;
    }
    return byExt;
  }

  /** Adds a part with its content type (an Override, or the Default of a picture extension). */
  add(name: string, data: PartData, type: string): void {
    this.set(name, data);
    if (this.contentType(name) === type) return;
    const xml = this.text(CONTENT_TYPES)!;
    const root = this.tree(CONTENT_TYPES);
    const ext = /\.([^./]+)$/.exec(name)?.[1] ?? '';
    const asDefault = type.startsWith('image/') && !root.kids.some((k) => /Default$/.test(k.name) && attrsAt(xml, k).Extension?.toLowerCase() === ext.toLowerCase());
    const prefix = root.name.includes(':') ? `${root.name.split(':')[0]}:` : '';
    const node = asDefault
      ? `<${prefix}Default Extension="${ext}" ContentType="${type}"/>`
      : `<${prefix}Override PartName="/${escAttr(name)}" ContentType="${type}"/>`;
    // Defaults stand before the overrides, as Office writes them.
    this.set(CONTENT_TYPES, splice(xml, [insertInto(xml, root, node, asDefault ? root.kids[0] : undefined)]));
  }

  /** Removes parts together with their relationship parts and content types. */
  removeParts(names: readonly string[]): void {
    if (names.length === 0) return;
    const gone = new Set(names.map((n) => `/${n}`.toLowerCase()));
    for (const name of names) {
      this.set(name, null);
      if (this.has(relsOf(name))) this.set(relsOf(name), null);
    }
    const xml = this.text(CONTENT_TYPES)!;
    const nodes = this.tree(CONTENT_TYPES).kids.filter((k) => /Override$/.test(k.name) && gone.has((attrsAt(xml, k).PartName ?? '').toLowerCase()));
    if (nodes.length > 0) this.set(CONTENT_TYPES, splice(xml, nodes.map((k) => ({ start: k.start, end: k.end, text: '' }))));
  }

  /** Lower-case names of the parts that `from` leads to (itself included). */
  reachable(from: string): Set<string> {
    const seen = new Set<string>();
    const todo = [from];
    while (todo.length > 0) {
      const part = todo.pop()!;
      const key = part.toLowerCase();
      if (seen.has(key)) continue;
      seen.add(key);
      for (const rel of this.rels(part)) if (!rel.external && this.has(rel.target)) todo.push(rel.target);
    }
    return seen;
  }

  /** Removes the parts of `candidates` nothing in the package leads to any more. */
  dropUnreachable(candidates: ReadonlySet<string>): void {
    if (candidates.size === 0) return;
    const live = this.reachable('');
    this.removeParts([...candidates].filter((name) => name !== '' && !live.has(name) && this.has(name)).map((name) => this.realName(name)));
  }

  /**
   * Copies a part for a second owner, with the parts below it (a chart with its workbook). Pictures and media, layouts,
   * masters, themes and other slides are shared, as PowerPoint does. `owner`: old -> new name of the parts above.
   * `from`: the package the part is read from (an earlier state of this one: what was copied before).
   */
  async copyPart(name: string, owner = new Map<string, string>(), from: DeckParts = this): Promise<string> {
    const known = owner.get(name.toLowerCase());
    if (known) return known;
    const copy = this.freshName(name);
    owner.set(name.toLowerCase(), copy);
    const text = isTextPart(name) ? from.text(name) : undefined;
    const data = text ?? (await from.bytes(name));
    if (data === undefined) throw new Error(`the part ${name} is missing`);
    this.add(copy, data, from.contentType(name) ?? 'application/octet-stream');
    await this.copyRels(name, copy, owner, from);
    return copy;
  }

  /** The part `name` of an earlier state for one more owner: the same part when it is still here, else a copy (`made`: the ones there are). */
  async sharePart(name: string, from: DeckParts, made: Map<string, string>): Promise<string> {
    const key = name.toLowerCase();
    if (this.has(name) && from.over.get(key)?.data === this.over.get(key)?.data) return this.realName(name);
    const known = made.get(key);
    if (known && this.has(known)) return known;
    const copy = await this.copyPart(from.realName(name), new Map(), from);
    made.set(key, copy);
    return copy;
  }

  private async copyRels(from: string, to: string, owner: Map<string, string>, source: DeckParts): Promise<void> {
    const xml = source.text(relsOf(from));
    if (xml === undefined) return;
    const edits: Splice[] = [];
    for (const node of parseXmlTree(xml).kids) {
      const rel = readRels(from, src(xml, node))[0];
      if (!rel || rel.external || !source.has(rel.target)) continue;
      const retarget = (target: string): void => {
        edits.push({ start: node.start, end: node.openEnd, text: withAttrs(xml.slice(node.start, node.openEnd), { Target: relativeTarget(to, target) }) });
      };
      const copied = owner.get(rel.target.toLowerCase());
      if (copied) {
        retarget(copied); // the notes page of a copied slide leads back to the copy
      } else if (rel.type === 'comments') {
        edits.push({ start: node.start, end: node.end, text: '' });
      } else if (!SHARED_RELS.has(rel.type)) {
        retarget(await this.copyPart(source.realName(rel.target), owner, source));
      } else if (source !== this) {
        retarget(await this.sharePart(rel.target, source, owner));
      }
    }
    // Same folder, so the kept relative targets stay right.
    this.set(relsOf(to), splice(xml, edits));
  }

  /** Turns the changes since `before` (a copy of `over`) into undo data. */
  diff(before: ReadonlyMap<string, { name: string; data: PartData | null }>): PartEdit[] {
    const out: PartEdit[] = [];
    for (const key of new Set([...before.keys(), ...this.over.keys()])) {
      const old = before.get(key);
      const now = this.over.get(key);
      if (old?.data === now?.data) continue;
      const name = (now ?? old)!.name;
      const a = old ? old.data : this.baseTexts.get(key);
      const b = now ? now.data : this.baseTexts.get(key);
      if (typeof a === 'string' && typeof b === 'string') out.push(textDiff(name, a, b));
      else out.push({ name, before: old?.data, after: now?.data });
    }
    return out;
  }

  /** Applies undo data backwards ('undo') or forwards ('redo'). */
  restore(parts: readonly PartEdit[], direction: 'undo' | 'redo'): void {
    const next = parts.map((edit): PartData | null | undefined => {
      if (!('at' in edit)) return direction === 'undo' ? edit.before : edit.after;
      const [now, then] = direction === 'undo' ? [edit.to, edit.from] : [edit.from, edit.to];
      const text = this.text(edit.name);
      if (text === undefined || !text.startsWith(now, edit.at)) throw new Error(`the part ${edit.name} is not in the expected state`);
      return text.slice(0, edit.at) + then + text.slice(edit.at + now.length);
    });
    parts.forEach((edit, i) => {
      const data = next[i];
      if (data === undefined) this.over.delete(edit.name.toLowerCase());
      else this.set(edit.name, data);
    });
  }

  /** Back to a copy of `over` taken before (an edit that failed half-way). */
  reset(before: ReadonlyMap<string, { name: string; data: PartData | null }>): void {
    this.over.clear();
    for (const [key, value] of before) this.over.set(key, value);
  }
}

/** Relationship types whose target is shared by a copied slide. */
const SHARED_RELS: ReadonlySet<string> = new Set(['slideLayout', 'slideMaster', 'notesMaster', 'theme', 'image', 'media', 'video', 'audio', 'hdphoto', 'slide', 'font', 'customXml']);

function readRels(part: string, xml: string): Relationship[] {
  return [...xml.matchAll(/<(?:\w+:)?Relationship\s[^>]*>/g)].map((m) => {
    const a = attrsOf(m[0]);
    const external = a.TargetMode === 'External';
    return {
      id: a.Id ?? '',
      type: (a.Type ?? '').replace(/^.*\//, ''),
      target: external ? (a.Target ?? '') : resolvePart(part, a.Target ?? ''),
      external,
    };
  });
}

const deckDecoder = new TextDecoder('utf-8', { fatal: true, ignoreBOM: true });

/** Reads the package for editing; refuses what must stay view-only. */
async function openDeckParts(data: Uint8Array, onYield?: () => void, onlyRead = false): Promise<DeckParts> {
  let zip: ZipPackage;
  try {
    zip = parseZip(data);
  } catch (err) {
    throw blocked(`This presentation cannot be edited: ${err instanceof Error ? err.message : String(err)}.`);
  }
  const names = zip.entries.map((e) => e.name.toLowerCase());
  if (!onlyRead && names.some((n) => n.startsWith('_xmlsignatures/'))) throw blocked('This presentation is digitally signed. An edit would break the signature, so it stays view-only.');
  if (!onlyRead && names.some((n) => n.endsWith('vbaproject.bin'))) throw blocked('This presentation has macros. It stays view-only.');
  const texts = new Map<string, string>();
  let total = 0;
  for (const entry of zip.entries) {
    if (!isTextPart(entry.name) || (!/^(?:ppt|_rels)\//i.test(entry.name) && entry.name.toLowerCase() !== CONTENT_TYPES.toLowerCase())) continue;
    total += entry.usize;
    if (total > MAX_DECK_XML) throw blocked('This presentation is too large to edit here.');
    try {
      texts.set(entry.name.toLowerCase(), deckDecoder.decode(await readEntry(zip, entry, onYield)));
    } catch {
      // Not UTF-8 or damaged: a slide like that is locked, a main part is refused below.
    }
  }
  const parts = new DeckParts(zip, texts);
  const presentation = parts.text(PRESENTATION);
  for (const name of [CONTENT_TYPES, '_rels/.rels', PRESENTATION, relsOf(PRESENTATION)]) {
    try {
      parts.tree(name);
    } catch {
      throw blocked('This presentation cannot be edited: its main parts are damaged or not in the usual place.');
    }
  }
  if (!isKnownPml(presentation!, 'p:presentation', parts.tree(PRESENTATION))) {
    throw blocked('This presentation cannot be edited: it is saved in a format (Strict Open XML) FileStudio only shows.');
  }
  if (kid(parts.tree(PRESENTATION), 'p:sldIdLst')?.kids.length && deckSlides(parts).length === 0) {
    throw blocked('This presentation cannot be edited: FileStudio does not find its slides.');
  }
  if (onlyRead) return parts;
  if (kid(parts.tree(PRESENTATION), 'p:modifyVerifier')) throw blocked('This presentation is protected with a password against changes. It stays view-only.');
  if (/macroEnabled/i.test(parts.contentType(PRESENTATION) ?? '')) throw blocked('This presentation has macros. It stays view-only.');
  return parts;
}

/** The root element and the usual prefixes (p, a, r) with the usual namespaces, not bound to anything else inside. */
function isKnownPml(xml: string, rootName: string, root: XNode): boolean {
  if (root.name !== rootName) return false;
  const at = attrsAt(xml, root);
  if (at['xmlns:p'] !== PML_NAMESPACES.p) return false;
  for (const m of xml.matchAll(/\sxmlns:([apr])\s*=\s*(?:"([^"]*)"|'([^']*)')/g)) if ((m[2] ?? m[3]) !== PML_NAMESPACES[m[1]]) return false;
  return true;
}

// ----- text of a shape, cell or notes page -----

/** A direct child of a paragraph other than its properties. */
interface TextPiece {
  type: 'text' | 'break' | 'locked';
  /** Text ('\v' for a break, U+FFFC for a locked piece). */
  text: string;
  /** `<a:rPr>` as written ('' = none). */
  rPr: string;
  xml: string;
  /** Written new by this edit (neighbours with the same rPr may be joined with it). */
  fresh?: boolean;
}

interface TextPara {
  open: string;
  pPr: string;
  pieces: TextPiece[];
  /** `<a:endParaRPr>` as written ('' = none). */
  end: string;
  /** The text of all pieces. */
  text: string;
}

const OBJECT_CHAR = '\uFFFC';
const paraText = (pieces: readonly TextPiece[]): string => pieces.map((p) => p.text).join('');

function readPiece(xml: string, node: XNode): TextPiece {
  const raw = src(xml, node);
  const rPr = src(xml, kid(node, 'a:rPr'));
  if (node.name === 'a:br') return { type: 'break', text: '\v', rPr, xml: raw };
  const t = kid(node, 'a:t');
  const plain = node.name === 'a:r' && node.kids.every((k) => k.name === 'a:rPr' || k.name === 'a:t') && node.kids.length <= 2 && !t?.kids.length;
  const inner = t ? xml.slice(t.openEnd, t.closeStart) : '';
  if (!plain || inner.includes('<')) return { type: 'locked', text: OBJECT_CHAR, rPr, xml: raw };
  // A line break Office writes as _x000B_ and an object character would count wrong: as locked text they stay as they are.
  const text = decodeXml(inner);
  if (/[\v\n\uFFFC]/.test(text)) return { type: 'locked', text: OBJECT_CHAR, rPr, xml: raw };
  return { type: 'text', text, rPr, xml: raw };
}

function readPara(xml: string, node: XNode): TextPara {
  const pieces = node.kids.filter((k) => k.name !== 'a:pPr' && k.name !== 'a:endParaRPr').map((k) => readPiece(xml, k));
  return {
    open: isSelfClosed(node) ? `${openTagBody(src(xml, node))}>` : xml.slice(node.start, node.openEnd),
    pPr: src(xml, kid(node, 'a:pPr')),
    pieces,
    end: src(xml, kid(node, 'a:endParaRPr')),
    text: paraText(pieces),
  };
}

const renameElement = (xml: string, to: string): string => {
  const from = /^<([^\s/>]+)/.exec(xml)?.[1];
  return from ? `<${to}${xml.slice(from.length + 1)}`.replace(new RegExp(`</${from}>$`), `</${to}>`) : '';
};
const asRPr = (end: string): string => (end ? renameElement(end, 'a:rPr') : '');
/** Run properties as the end-of-paragraph ones: no link there. */
const asEnd = (rPr: string): string => (rPr ? renameElement(withoutLink(rPr), 'a:endParaRPr') : '');

function withoutLink(rPr: string): string {
  return /<a:hlink/.test(rPr) ? new XEl(rPr).remove('a:hlinkClick', 'a:hlinkMouseOver').toString() : rPr;
}

const textRun = (text: string, rPr: string): TextPiece => ({ type: 'text', text, rPr, xml: `<a:r>${rPr}<a:t>${escText(text)}</a:t></a:r>`, fresh: true });

/** New text with '\v' as runs and breaks. */
function newPieces(text: string, rPr: string): TextPiece[] {
  return text.split('\v').flatMap((line, i): TextPiece[] => [
    ...(i > 0 ? [{ type: 'break' as const, text: '\v', rPr, xml: rPr ? `<a:br>${rPr}</a:br>` : '<a:br/>', fresh: true }] : []),
    ...(line ? [textRun(line, rPr)] : []),
  ]);
}

/** The pieces of a paragraph cut at an offset. */
function cutPieces(pieces: readonly TextPiece[], at: number): [TextPiece[], TextPiece[]] {
  const left: TextPiece[] = [];
  const right: TextPiece[] = [];
  let pos = 0;
  for (const piece of pieces) {
    const len = piece.text.length;
    if (pos + len <= at) left.push(piece);
    else if (pos >= at) right.push(piece);
    else {
      left.push(textRun(piece.text.slice(0, at - pos), piece.rPr));
      right.push(textRun(piece.text.slice(at - pos), piece.rPr));
    }
    pos += len;
  }
  return [left, right];
}

/** Joins a piece written by this edit with a neighbour of the same format. */
function joinPieces(pieces: readonly TextPiece[]): TextPiece[] {
  const out: TextPiece[] = [];
  for (const piece of pieces) {
    const last = out[out.length - 1];
    if (last?.type === 'text' && piece.type === 'text' && last.rPr === piece.rPr && (last.fresh || piece.fresh)) out[out.length - 1] = textRun(last.text + piece.text, piece.rPr);
    else if (piece.type !== 'text' || piece.text !== '' || !piece.fresh) out.push(piece);
  }
  return out;
}

const paraXml = (p: Omit<TextPara, 'text'>): string => {
  const body = p.pPr + p.pieces.map((x) => x.xml).join('') + p.end;
  return body ? `${p.open}${body}</a:p>` : `${p.open.slice(0, -1)}/>`;
};

function checkPos(paras: readonly unknown[], textOf: (i: number) => string, [p, o]: PptxTextPos): void {
  const text = p < paras.length ? textOf(p) : undefined;
  if (text === undefined || o > text.length) throw new EngineRefusal('invalid', TEXT_CHANGED);
  if (o > 0 && o < text.length && /^[\uD800-\uDBFF][\uDC00-\uDFFF]$/.test(text.slice(o - 1, o + 1))) throw new EngineRefusal('invalid', 'The position is inside a character. Nothing was changed.');
}

const LOCKED_PIECE = 'This text has a locked piece (a field such as the slide number, or an equation). FileStudio keeps it: select the text beside it.';

/** The text body `body` (p:txBody / a:txBody) with a range replaced. */
function replaceInBody(xml: string, body: XNode, from: PptxTextPos, to: PptxTextPos, text: string, style?: PptxTextStyle): Splice[] {
  const nodes = body.kids.filter((k) => k.name === 'a:p');
  if (to[0] < from[0] || (to[0] === from[0] && to[1] < from[1])) throw new EngineRefusal('invalid', 'The range is not valid.');
  const cache = new Map<number, TextPara>();
  const para = (i: number): TextPara => {
    let p = cache.get(i);
    if (!p) cache.set(i, (p = readPara(xml, nodes[i])));
    return p;
  };
  checkPos(nodes, (i) => para(i).text, from);
  checkPos(nodes, (i) => para(i).text, to);
  const first = para(from[0]);
  const last = para(to[0]);
  const [before, afterFirst] = cutPieces(first.pieces, from[1]);
  const after = cutPieces(last.pieces, to[1])[1];
  const removed: TextPiece[] = from[0] === to[0] ? cutPieces(afterFirst, to[1] - from[1])[0] : [...afterFirst, ...cutPieces(last.pieces, to[1])[0]];
  for (let i = from[0] + 1; i < to[0]; i++) removed.push(...para(i).pieces);
  if (removed.some((piece) => piece.type === 'locked')) throw blocked(LOCKED_PIECE);

  // The new text looks like the text it replaces, else like the text before it, else like the text after it.
  const model = removed.find((piece) => piece.text) ?? before[before.length - 1] ?? after[0];
  let rPr = model ? model.rPr : asRPr(first.end);
  // Text typed at the edge of a link is not part of the link.
  if (removed.length === 0 && /<a:hlink/.test(rPr) && !(before.length > 0 && after.length > 0 && before[before.length - 1].rPr === after[0].rPr)) rPr = withoutLink(rPr);
  if (/\serr=/.test(rPr)) rPr = rPr.replace(/^<[^>]*>/, (tag) => withAttrs(tag, { err: null }));
  if (style) rPr = applyTextStyle(rPr || '<a:rPr/>', style, 'a:rPr');

  const lines = text.split('\n');
  const out: string[] = [];
  lines.forEach((line, i) => {
    const firstLine = i === 0;
    const lastLine = i === lines.length - 1;
    const pieces = joinPieces([...(firstLine ? before : []), ...newPieces(line, rPr), ...(lastLine ? after : [])]);
    // Joined paragraphs look like the first one, unless nothing of it is left.
    const props = lastLine && firstLine && from[0] !== to[0] && before.length === 0 && line === '' && after.length > 0 ? last : first;
    const end = pieces.length === 0 ? asEnd(rPr) || props.end : lastLine ? last.end : first.end;
    out.push(paraXml({ open: props.open, pPr: props.pPr, pieces, end }));
  });
  return [{ start: nodes[from[0]].start, end: nodes[to[0]].end, text: out.join('') }];
}

// An op made on an older text (`was`): where its positions are in the text of now.

const TEXT_CHANGED = 'The text on the slide is not the same any more. Nothing was changed.';
/** Largest table (words × words) for comparing two texts; larger changes count as one replaced piece. */
const MAX_WORD_TABLE = 1_000_000;

/** Pieces of `was` that are still in `now`: [index in was, index in now, length], in order. */
function keptPieces(was: string, now: string): Array<[number, number, number]> {
  const max = Math.min(was.length, now.length);
  let head = 0;
  while (head < max && was[head] === now[head]) head++;
  if (head > 0 && /[\uD800-\uDBFF]/.test(was[head - 1])) head--;
  let tail = 0;
  while (tail < max - head && was[was.length - 1 - tail] === now[now.length - 1 - tail]) tail++;
  if (tail > 0 && /[\uDC00-\uDFFF]/.test(was[was.length - tail])) tail--;
  const out: Array<[number, number, number]> = [];
  const add = (a: number, b: number, length: number): void => {
    const last = out[out.length - 1];
    if (last && last[0] + last[2] === a && last[1] + last[2] === b) last[2] += length;
    else if (length > 0) out.push([a, b, length]);
  };
  add(0, 0, head);
  const words = (text: string): string[] => text.slice(head, text.length - tail).match(/[\p{L}\p{N}]+|[^\p{L}\p{N}]/gu) ?? [];
  const [a, b] = [words(was), words(now)];
  if (a.length > 0 && b.length > 0 && (a.length + 1) * (b.length + 1) <= MAX_WORD_TABLE) {
    // Longest common subsequence of the words in between.
    const width = b.length + 1;
    const table = new Uint32Array((a.length + 1) * width);
    for (let i = a.length - 1; i >= 0; i--) {
      for (let j = b.length - 1; j >= 0; j--) table[i * width + j] = a[i] === b[j] ? table[(i + 1) * width + j + 1] + 1 : Math.max(table[(i + 1) * width + j], table[i * width + j + 1]);
    }
    let [i, j, p, q] = [0, 0, head, head];
    while (i < a.length && j < b.length) {
      if (a[i] === b[j]) {
        add(p, q, a[i].length);
        p += a[i++].length;
        q += b[j++].length;
      } else if (table[(i + 1) * width + j] >= table[i * width + j + 1]) p += a[i++].length;
      else q += b[j++].length;
    }
  }
  add(was.length - tail, now.length - tail, tail);
  return out;
}

/**
 * The range from..to of `was` in `now`: the parts of it that are still there. Never empty: when nothing is left (or the range
 * was empty) one empty range, behind what was put in at that place.
 */
function rangesNow(was: string, now: string, from: number, to: number): Array<[number, number]> {
  const kept = keptPieces(was, now);
  const out: Array<[number, number]> = [];
  for (const [a, b, length] of kept) {
    const [start, end] = [Math.max(a, from), Math.min(a + length, to)];
    if (start < end) out.push([b + start - a, b + end - a]);
  }
  if (out.length > 0) return out;
  const next = kept.find(([a, , length]) => a + length > from);
  const at = next ? next[1] + Math.max(0, from - next[0]) : now.length;
  return [[at, at]];
}

function indexOfPos(text: string, [p, o]: PptxTextPos): number {
  const lines = text.split('\n');
  if (p >= lines.length || o > lines[p].length) throw new EngineRefusal('invalid', TEXT_CHANGED);
  return lines.slice(0, p).reduce((n, line) => n + line.length + 1, 0) + o;
}

function posOfIndex(text: string, index: number): PptxTextPos {
  const lines = text.slice(0, index).split('\n');
  return [lines.length - 1, lines[lines.length - 1].length];
}

/** `text`, made from `was` while the notes became `now`: both changes together. */
function mergeText(was: string, now: string, text: string): string {
  if (was === now) return text;
  const max = Math.min(was.length, text.length);
  let head = 0;
  while (head < max && was[head] === text[head]) head++;
  if (head > 0 && /[\uD800-\uDBFF]/.test(was[head - 1])) head--;
  let tail = 0;
  while (tail < max - head && was[was.length - 1 - tail] === text[text.length - 1 - tail]) tail++;
  if (tail > 0 && /[\uDC00-\uDFFF]/.test(was[was.length - tail])) tail--;
  if (head + tail === was.length && was.length === text.length) return now;
  let out = now;
  const ranges = rangesNow(was, now, head, was.length - tail);
  for (const [i, [a, b]] of [...ranges.entries()].reverse()) out = out.slice(0, a) + (i === 0 ? text.slice(head, text.length - tail) : '') + out.slice(b);
  return out;
}

/** Direct text format of an a:rPr / a:endParaRPr / a:defRPr element. */
function applyTextStyle(rPr: string, style: PptxTextStyle, name: string, clear = false): string {
  const el = new XEl(rPr);
  if (clear) {
    const a = attrsOf(el.open);
    el.open = withAttrs(`<${name}/>`, { lang: a.lang, altLang: a.altLang });
    const keep = el.kids.filter((k) => /^a:(?:hlinkClick|hlinkMouseOver|rtl|extLst)$/.test(k.name));
    el.kids.splice(0, el.kids.length, ...keep);
  }
  const onOff = (value: boolean | null | undefined): string | null | undefined => (value === undefined || value === null ? value : value ? '1' : '0');
  el.attrs({
    sz: style.size === undefined || style.size === null ? style.size : Math.round(style.size * 100),
    b: onOff(style.bold),
    i: onOff(style.italic),
    u: style.underline === undefined || style.underline === null ? style.underline : style.underline ? 'sng' : 'none',
    strike: style.strike === undefined || style.strike === null ? style.strike : style.strike ? 'sngStrike' : 'noStrike',
    baseline: style.script === undefined || style.script === null ? style.script : { 1: '30000', 0: '0', [-1]: '-25000' }[style.script],
  });
  if (style.color !== undefined) {
    el.remove(...FILLS);
    if (style.color !== null) el.add(solidFill(style.color), RPR_ORDER);
  }
  if (style.highlight !== undefined) {
    el.remove('a:highlight');
    if (style.highlight !== null) el.add(`<a:highlight>${colorXml(style.highlight)}</a:highlight>`, RPR_ORDER);
  }
  if (style.font !== undefined) {
    // As PowerPoint: the font is set for Latin and complex scripts; East Asian text keeps its font.
    el.remove('a:latin', 'a:cs');
    if (style.font !== null) {
      const face = escAttr(style.font);
      el.add(`<a:latin typeface="${face}"/>`, RPR_ORDER).add(`<a:cs typeface="${face}"/>`, RPR_ORDER);
    }
  }
  return el.toString();
}

/** A range of a text body with another format (a locked piece takes the format too: only its a:rPr changes). */
function formatInBody(xml: string, body: XNode, from: PptxTextPos, to: PptxTextPos, style: PptxTextStyle, clear: boolean): Splice[] {
  return changeRuns(xml, body, from, to, (rPr, name) => applyTextStyle(rPr, style, name, clear));
}

/** Writes the run properties of a range new: `change` gets the a:rPr or a:endParaRPr element. */
function changeRuns(xml: string, body: XNode, from: PptxTextPos, to: PptxTextPos, change: (rPr: string, name: string) => string): Splice[] {
  const nodes = body.kids.filter((k) => k.name === 'a:p');
  if (to[0] < from[0] || (to[0] === from[0] && to[1] < from[1])) throw new EngineRefusal('invalid', 'The range is not valid.');
  const out: Splice[] = [];
  for (const pos of [from, to]) checkPos(nodes, (i) => readPara(xml, nodes[i]).text, pos);
  for (let i = from[0]; i <= to[0]; i++) {
    const p = readPara(xml, nodes[i]);
    const a = i === from[0] ? from[1] : 0;
    const b = i === to[0] ? to[1] : p.text.length;
    const [left, rest] = cutPieces(p.pieces, a);
    const [mid, right] = cutPieces(rest, b - a);
    const styled = mid.map((piece): TextPiece => {
      if (piece.type === 'locked' && !/^<a:(?:fld|r)\b/.test(piece.xml)) return piece; // an equation
      const rPr = change(piece.rPr || '<a:rPr/>', 'a:rPr');
      if (piece.type === 'text') return textRun(piece.text, rPr);
      const at = piece.rPr ? piece.xml.indexOf(piece.rPr) : piece.xml.indexOf('>') + 1;
      const xmlOut = !piece.rPr && /^[^>]*\/>$/.test(piece.xml) ? `${openTagBody(piece.xml)}>${rPr}</a:br>` : piece.xml.slice(0, at) + rPr + piece.xml.slice(at + piece.rPr.length);
      return { ...piece, rPr, xml: xmlOut };
    });
    // The end mark goes with the text when the range reaches it (always in an empty paragraph).
    const end = b === p.text.length && (p.end || p.pieces.length === 0) ? change(p.end || '<a:endParaRPr/>', 'a:endParaRPr') : p.end;
    const text = paraXml({ ...p, pieces: joinPieces([...left, ...styled, ...right]), end });
    out.push({ start: nodes[i].start, end: nodes[i].end, text });
  }
  return out;
}

const ALIGN_XML = { left: 'l', center: 'ctr', right: 'r', justify: 'just' } as const;
const INDENT_EMU = 457200;

/** Paragraph properties of the paragraphs first..last. `inherited(p, level)`: the style chain below the paragraph's own a:pPr. */
function styleParagraphs(xml: string, body: XNode, first: number, last: number, style: PptxParagraphStyle, inherited: (lvl: number) => string[]): Splice[] {
  const nodes = body.kids.filter((k) => k.name === 'a:p');
  if (first > last || last >= nodes.length) throw new EngineRefusal('invalid', TEXT_CHANGED);
  const out: Splice[] = [];
  for (let i = first; i <= last; i++) {
    const node = nodes[i];
    const old = kid(node, 'a:pPr');
    const el = new XEl(src(xml, old) || '<a:pPr/>');
    const own = attrsOf(el.open);
    const oldLevel = Math.min(8, Math.max(0, Number(own.lvl) || 0));
    const level = style.level ?? oldLevel;
    if (style.align !== undefined) el.attrs({ algn: style.align && ALIGN_XML[style.align] });
    if (level !== oldLevel) {
      el.attrs({ lvl: level === 0 ? null : level });
      if (own.marL !== undefined) el.attrs({ marL: Math.min(51206400, Math.max(0, (Number(own.marL) || 0) + (level - oldLevel) * INDENT_EMU)) });
    }
    if (style.bullet !== undefined) {
      const bullet = style.bullet;
      el.remove('a:buNone', 'a:buAutoNum', 'a:buChar', 'a:buBlip');
      if (bullet === null) {
        el.remove(...BULLET_KIDS).attrs({ marL: null, indent: null });
      } else if (bullet === 'none') {
        el.remove(...BULLET_KIDS).add('<a:buNone/>', PPR_ORDER).attrs({ marL: 0, indent: 0 });
      } else {
        // Without a hanging indent (a text box) the bullet would stand on the text: PowerPoint's own values.
        const own2 = attrsOf(el.open);
        const chain = inherited(level).map((s) => attrsOf(/^<[^>]*>/.exec(s)?.[0] ?? ''));
        const indent = Number(own2.indent ?? chain.find((a) => a.indent !== undefined)?.indent ?? 0);
        const width = 'char' in bullet ? 285750 : 342900;
        if (!(indent < 0)) el.attrs({ marL: level * INDENT_EMU + width, indent: -width });
        if ('char' in bullet) {
          el.remove('a:buFont', 'a:buFontTx').add(`<a:buFont typeface="Arial" panose="020B0604020202020204" pitchFamily="34" charset="0"/>`, PPR_ORDER);
          el.add(`<a:buChar char="${escAttr(bullet.char)}"/>`, PPR_ORDER);
        } else {
          el.remove('a:buFont', 'a:buFontTx').add('<a:buFont typeface="+mj-lt"/>', PPR_ORDER);
          el.add(`<a:buAutoNum type="${bullet.number}"${bullet.start !== undefined && bullet.start !== 1 ? ` startAt="${bullet.start}"` : ''}/>`, PPR_ORDER);
        }
      }
    }
    const spacing = (name: string, value: number | null | undefined, inner: (v: number) => string): void => {
      if (value === undefined) return;
      el.remove(name);
      if (value !== null) el.add(`<${name}>${inner(value)}</${name}>`, PPR_ORDER);
    };
    const points = (v: number): string => `<a:spcPts val="${Math.round(v * 100)}"/>`;
    spacing('a:lnSpc', style.lineSpacing, (v) => `<a:spcPct val="${Math.round(v * 1000)}"/>`);
    spacing('a:spcBef', style.before, points);
    spacing('a:spcAft', style.after, points);
    const text = el.toString();
    const pPr = text === '<a:pPr/>' ? '' : text;
    if (old) out.push({ start: old.start, end: old.end, text: pPr });
    else if (pPr) out.push(insertInto(xml, node, pPr, node.kids[0]));
  }
  return out;
}

// ----- links -----

const JUMPS: Record<PptxJump, string> = { next: 'nextslide', previous: 'previousslide', first: 'firstslide', last: 'lastslide', end: 'endshow' };

/** The link of an a:hlinkClick element. */
function readLink(tag: string, rels: readonly Relationship[]): PptxLinkInfo {
  const a = attrsOf(tag);
  const action = a.action ?? '';
  const jump = /^ppaction:\/\/hlinkshowjump\?jump=(\w+)$/i.exec(action)?.[1].toLowerCase();
  const known = (Object.keys(JUMPS) as PptxJump[]).find((k) => JUMPS[k] === jump);
  if (known) return { jump: known };
  const rel = a['r:id'] ? rels.find((r) => r.id === a['r:id']) : undefined;
  if (rel && !rel.external && rel.type === 'slide') return { slide: rel.target };
  if (rel?.external && !action && /^(?:https?|mailto):/i.test(rel.target)) return { url: rel.target };
  return { other: rel?.target || action };
}

/** The address as it is written into the file (Office takes only a valid one); undefined = not a web or mail address. */
function linkAddress(url: string): string | undefined {
  let href: string;
  try {
    const parsed = new URL(url.trim());
    if (!['http:', 'https:', 'mailto:'].includes(parsed.protocol) || (parsed.protocol === 'mailto:' && !/^[^@\s]+@[^@\s]+/.test(parsed.pathname))) return undefined;
    href = parsed.href;
  } catch {
    return undefined;
  }
  return href.replace(/%(?![0-9A-Fa-f]{2})/g, '%25').replace(/[\s"<>\\^`{|}\x7f-\uffff]+/g, (c) => encodeURIComponent(c));
}

// ----- effective text format (for the toolbar and the text editor) -----

interface TextContext {
  markup: PartMarkup;
  /** Style chain below the paragraph's own a:pPr. */
  chain(lvl: number): string[];
  /** Colour of the shape's p:style fontRef. */
  fontRef?: string;
  fonts: { major: string; minor: string };
}

function plainHex(xml: string | undefined, markup: PartMarkup): string | undefined {
  const m = xml && /<a:(srgbClr|schemeClr|sysClr)\b([^>]*)>/.exec(xml);
  if (!m) return undefined;
  const a = attrsOf(m[0]);
  const hex = m[1] === 'srgbClr' ? a.val : m[1] === 'sysClr' ? a.lastClr : schemeColor(a.val ?? '', markup);
  if (!hex || !/^[0-9A-Fa-f]{6}$/.test(hex)) return undefined;
  // lumMod / lumOff, the way the colour picker writes lighter and darker theme colours.
  const val = (name: string): number | undefined => {
    const v = new RegExp(`<a:${name}\\s+val="(\\d+)"`).exec(xml)?.[1];
    return v === undefined ? undefined : Number(v) / 100000;
  };
  const mod = val('lumMod');
  const off = val('lumOff');
  if (mod === undefined && off === undefined) return hex.toUpperCase();
  const [h, s, l] = rgbToHsl([0, 2, 4].map((i) => parseInt(hex.slice(i, i + 2), 16) / 255));
  return hslToRgb([h, s, clamp01(l * (mod ?? 1) + (off ?? 0))]).map((c) => Math.round(clamp01(c) * 255).toString(16).padStart(2, '0')).join('').toUpperCase();
}

/** Effective format of a run: its a:rPr, then the inherited a:defRPr elements. */
function effectiveStyle(rPr: string, chain: readonly string[], ctx: TextContext): Omit<PptxTextRun, 'text' | 'type'> {
  const defs = chain.map((s) => /<a:defRPr\b[^>]*?(?:\/>|>[\s\S]*?<\/a:defRPr>)/.exec(s)?.[0] ?? '').filter(Boolean);
  const all = rPr ? [rPr, ...defs] : defs;
  const heads = all.map((s) => attrsOf(/^<[^>]*>/.exec(s)?.[0] ?? ''));
  const attr = (name: string): string | undefined => heads.find((a) => a[name] !== undefined)?.[name];
  const child = (re: RegExp): string | undefined => {
    for (const s of all) {
      const hit = re.exec(s.replace(/<a:ln\b[^>]*?(?:\/>|>[\s\S]*?<\/a:ln>)/, ''))?.[0];
      if (hit) return hit;
    }
    return undefined;
  };
  const on = (v: string | undefined): boolean => v === '1' || v === 'true';
  const link = /<a:hlinkClick\b/.test(rPr);
  const baseline = Number(attr('baseline')) || 0;
  const face = attrsOf(child(/<a:latin\b[^>]*>/) ?? '').typeface ?? '+mn-lt';
  const ownFill = /<a:solidFill>[\s\S]*?<\/a:solidFill>/.exec(rPr.replace(/<a:ln\b[^>]*?(?:\/>|>[\s\S]*?<\/a:ln>)/, ''))?.[0];
  const color = plainHex(ownFill, ctx.markup) ?? plainHex(ctx.fontRef, ctx.markup) ?? plainHex(child(/<a:solidFill>[\s\S]*?<\/a:solidFill>/), ctx.markup) ?? schemeColor('tx1', ctx.markup);
  const highlight = plainHex(/<a:highlight>[\s\S]*?<\/a:highlight>/.exec(rPr)?.[0], ctx.markup);
  const size = Number(attr('sz'));
  const font = face.startsWith('+mj') ? ctx.fonts.major : face.startsWith('+mn') ? ctx.fonts.minor : face;
  return {
    bold: on(attr('b')),
    italic: on(attr('i')),
    underline: (attr('u') ?? 'none') !== 'none' || link,
    strike: (attr('strike') ?? 'noStrike') !== 'noStrike',
    script: baseline > 0 ? 1 : baseline < 0 ? -1 : 0,
    size: size > 0 ? size / 100 : 18,
    ...(font ? { font } : {}),
    ...(link ? { color: schemeColor('hlink', ctx.markup) ?? color } : color ? { color } : {}),
    ...(highlight ? { highlight } : {}),
    ...(link ? { link: true } : {}),
  };
}

function textModel(xml: string, body: XNode, ctx: TextContext): PptxTextParagraph[] {
  return body.kids
    .filter((k) => k.name === 'a:p')
    .map((node): PptxTextParagraph => {
      const p = readPara(xml, node);
      const level = Math.min(8, Math.max(0, Number(firstTagAttrs(p.pPr, 'a:pPr').lvl) || 0));
      const chain = ctx.chain(level);
      const all = [p.pPr, ...chain];
      const align = all.map((s) => attrsOf(/^<[^>]*>/.exec(s)?.[0] ?? '').algn).find((a) => a !== undefined);
      const bulletXml = all.map((s) => /<a:bu(?:None|Char|AutoNum|Blip)\b[^>]*>/.exec(s)?.[0]).find(Boolean) ?? '';
      const b = attrsOf(bulletXml);
      const start = Number(b.startAt) || 1;
      const bullet: PptxBullet = bulletXml.startsWith('<a:buChar') ? { char: b.char || '•' } : bulletXml.startsWith('<a:buAutoNum') ? { number: b.type ?? 'arabicPeriod', ...(start > 1 ? { start } : {}) } : bulletXml.startsWith('<a:buBlip') ? { char: '•' } : 'none';
      return {
        text: p.text,
        runs: p.pieces.map((piece) => ({
          text: piece.text,
          type: piece.type,
          ...(piece.type === 'locked' ? { shown: paragraphText(piece.xml) } : {}),
          ...effectiveStyle(piece.rPr, chain, ctx),
        })),
        end: effectiveStyle(p.end || (p.pieces[p.pieces.length - 1]?.rPr ?? ''), chain, ctx),
        align: align === 'ctr' ? 'center' : align === 'r' ? 'right' : align === 'just' || align === 'dist' ? 'justify' : 'left',
        level,
        bullet,
      };
    });
}

// ----- shapes of a slide -----

/** Properties element of each drawable node. */
const NV_NAMES: Record<string, string> = {
  'p:sp': 'p:nvSpPr',
  'p:cxnSp': 'p:nvCxnSpPr',
  'p:pic': 'p:nvPicPr',
  'p:graphicFrame': 'p:nvGraphicFramePr',
  'p:grpSp': 'p:nvGrpSpPr',
};

interface ShapeEntry {
  id: string;
  /** p:sp, p:cxnSp, p:pic, p:graphicFrame, p:grpSp or mc:AlternateContent (locked: equations, ink, 3D models, …). */
  node: XNode;
  cNvPr?: XNode;
  parent?: ShapeEntry;
}

interface SlideShapes {
  xml: string;
  root: XNode;
  spTree: XNode;
  list: ShapeEntry[];
  byId: Map<string, ShapeEntry>;
  /** Replacements that write the computed ids (doubled or missing ids in the file). */
  idFixes: Splice[];
  maxId: number;
}

const isDrawable = (node: XNode): boolean => DRAWABLE_NODES.has(node.name);

/**
 * Every shape with the id it is addressed by: its cNvPr id; when that id was used before on the slide (or is missing or not a
 * number) the next free number, always in the same document order.
 */
function readShapes(xml: string, root: XNode): SlideShapes {
  const spTree = path(root, 'p:cSld', 'p:spTree');
  if (!spTree) throw new Error('the slide has no shape tree');
  let maxId = 0;
  for (const node of walkNodes(spTree)) {
    if (!node.name.endsWith(':cNvPr')) continue;
    const id = Number(attrsAt(xml, node).id);
    if (Number.isInteger(id) && id > maxId && id < 0x7fffffff) maxId = id;
  }
  const out: SlideShapes = { xml, root, spTree, list: [], byId: new Map(), idFixes: [], maxId };
  const seen = new Set<string>([attrsAt(xml, path(spTree, 'p:nvGrpSpPr', 'p:cNvPr')).id ?? '']);
  const visit = (node: XNode, parent?: ShapeEntry): void => {
    for (const child of node.kids) {
      if (!isDrawable(child)) continue;
      const nv = NV_NAMES[child.name];
      const holder = nv ? kid(child, nv) : (kid(child, 'mc:Choice') ?? child);
      const cNvPr = nv ? kid(holder, 'p:cNvPr') : [...walkNodes(holder ?? child)].find((n) => n.name.endsWith(':cNvPr'));
      let id = attrsAt(xml, cNvPr).id ?? '';
      if (!/^[1-9]\d{0,9}$/.test(id) || seen.has(id)) {
        id = String(++out.maxId);
        // The other versions in an mc:AlternateContent have the same id.
        const old = attrsAt(xml, cNvPr).id;
        const same = nv ? [cNvPr] : [...walkNodes(child)].filter((n) => n === cNvPr || (n.name.endsWith(':cNvPr') && old !== undefined && attrsAt(xml, n).id === old));
        for (const n of same) if (n) out.idFixes.push({ start: n.start, end: n.openEnd, text: withAttrs(xml.slice(n.start, n.openEnd), { id }) });
      }
      seen.add(id);
      const entry: ShapeEntry = { id, node: child, cNvPr, parent };
      out.list.push(entry);
      out.byId.set(id, entry);
      if (child.name === 'p:grpSp') visit(child, entry);
    }
  };
  visit(spTree);
  return out;
}

const spPrOf = (node: XNode): XNode | undefined => kid(node, node.name === 'p:grpSp' ? 'p:grpSpPr' : 'p:spPr');
const xfrmOf = (node: XNode): XNode | undefined => (node.name === 'p:graphicFrame' ? kid(node, 'p:xfrm') : kid(spPrOf(node), 'a:xfrm'));
const tableOf = (node: XNode): XNode | undefined => (node.name === 'p:graphicFrame' ? path(node, 'a:graphic', 'a:graphicData', 'a:tbl') : undefined);
const placeholderOf = (node: XNode): XNode | undefined => path(node, NV_NAMES[node.name] ?? '', 'p:nvPr', 'p:ph');

interface Box {
  x: number;
  y: number;
  w: number;
  h: number;
  rot: number;
  flipH: boolean;
  flipV: boolean;
}

/** EMU box of an a:xfrm / p:xfrm, or undefined without position or size. */
function readBox(xml: string, xfrm: XNode | undefined): Box | undefined {
  const off = attrsAt(xml, kid(xfrm, 'a:off'));
  const ext = attrsAt(xml, kid(xfrm, 'a:ext'));
  const [x, y, w, h] = [off.x, off.y, ext.cx, ext.cy].map((v) => (v === undefined ? NaN : Number(v)));
  if (![x, y, w, h].every(Number.isFinite)) return undefined;
  const a = attrsAt(xml, xfrm);
  return { x, y, w, h, rot: Number(a.rot) || 0, flipH: a.flipH === '1' || a.flipH === 'true', flipV: a.flipV === '1' || a.flipV === 'true' };
}

/** Replacements that give a shape the box (a group keeps its child space, so its children scale with it). */
function writeBox(xml: string, node: XNode, box: Box): Splice[] {
  const flags = { rot: box.rot ? Math.round(box.rot) : null, flipH: box.flipH ? 1 : null, flipV: box.flipV ? 1 : null };
  const off = `<a:off x="${Math.round(box.x)}" y="${Math.round(box.y)}"/>`;
  const ext = `<a:ext cx="${Math.round(box.w)}" cy="${Math.round(box.h)}"/>`;
  const xfrm = xfrmOf(node);
  if (xfrm) {
    const el = new XEl(src(xml, xfrm)).attrs(flags).remove('a:off', 'a:ext');
    el.kids.unshift({ name: 'a:off', xml: off }, { name: 'a:ext', xml: ext });
    return [{ start: xfrm.start, end: xfrm.end, text: el.toString() }];
  }
  const spPr = spPrOf(node);
  if (!spPr || node.name === 'p:grpSp') throw blocked('This object has no position of its own. It cannot be moved here.');
  return [insertInto(xml, spPr, withAttrs('<a:xfrm>', flags) + off + ext + '</a:xfrm>', spPr.kids[0])];
}

/** How a group puts its children on the slide (or into the group around it): scaled and mirrored about its middle, then turned. */
interface GroupSpace {
  /** Middle of the group, outside and in the space of its children. */
  x: number;
  y: number;
  cx: number;
  cy: number;
  sx: number;
  sy: number;
  rot: number;
  flipH: boolean;
  flipV: boolean;
}

function groupSpace(xml: string, node: XNode): GroupSpace | undefined {
  const xfrm = xfrmOf(node);
  const box = readBox(xml, xfrm);
  if (!box) return undefined;
  const off = attrsAt(xml, kid(xfrm, 'a:chOff'));
  const ext = attrsAt(xml, kid(xfrm, 'a:chExt'));
  const child = { x: Number(off.x ?? box.x), y: Number(off.y ?? box.y), w: Number(ext.cx ?? box.w), h: Number(ext.cy ?? box.h) };
  if (!Object.values(child).every(Number.isFinite)) return undefined;
  return {
    x: box.x + box.w / 2,
    y: box.y + box.h / 2,
    cx: child.x + child.w / 2,
    cy: child.y + child.h / 2,
    sx: child.w > 0 && box.w > 0 ? box.w / child.w : 1,
    sy: child.h > 0 && box.h > 0 ? box.h / child.h : 1,
    rot: box.rot,
    flipH: box.flipH,
    flipV: box.flipV,
  };
}

const FULL_TURN = 21600000;
const turned = (rot: number): number => ((rot % FULL_TURN) + FULL_TURN) % FULL_TURN;
/** An object that lies on its side (45 to 135 degrees): its width runs along the height of the group. */
const liesOnSide = (rot: number): boolean => {
  const a = turned(rot) % (FULL_TURN / 2);
  return a >= FULL_TURN / 8 && a < (FULL_TURN * 3) / 8;
};
const rotated = (x: number, y: number, rot: number): [number, number] => {
  const a = (rot / 60000) * (Math.PI / 180);
  return [x * Math.cos(a) - y * Math.sin(a), x * Math.sin(a) + y * Math.cos(a)];
};

/** The box of a child as it is outside of its group. */
function outOfGroup(g: GroupSpace, b: Box): Box {
  const [kx, ky] = liesOnSide(b.rot) ? [g.sy, g.sx] : [g.sx, g.sy];
  const [w, h] = [b.w * kx, b.h * ky];
  const [x, y] = rotated((b.x + b.w / 2 - g.cx) * g.sx * (g.flipH ? -1 : 1), (b.y + b.h / 2 - g.cy) * g.sy * (g.flipV ? -1 : 1), g.rot);
  return { x: g.x + x - w / 2, y: g.y + y - h / 2, w, h, rot: turned(g.rot + (g.flipH !== g.flipV ? -b.rot : b.rot)), flipH: b.flipH !== g.flipH, flipV: b.flipV !== g.flipV };
}

/** The other way round. */
function intoGroup(g: GroupSpace, b: Box): Box {
  const rot = turned((b.rot - g.rot) * (g.flipH !== g.flipV ? -1 : 1));
  const [kx, ky] = liesOnSide(rot) ? [g.sy, g.sx] : [g.sx, g.sy];
  const [w, h] = [b.w / kx, b.h / ky];
  const [x, y] = rotated(b.x + b.w / 2 - g.x, b.y + b.h / 2 - g.y, -g.rot);
  return { x: g.cx + (x * (g.flipH ? -1 : 1)) / g.sx - w / 2, y: g.cy + (y * (g.flipV ? -1 : 1)) / g.sy - h / 2, w, h, rot, flipH: b.flipH !== g.flipH, flipV: b.flipV !== g.flipV };
}

/** The spaces of the groups around a shape, the inner one first; undefined when one has no place in the file. */
function spacesOf(xml: string, shape: ShapeEntry): GroupSpace[] | undefined {
  const out: GroupSpace[] = [];
  for (let p = shape.parent; p; p = p.parent) {
    const space = groupSpace(xml, p.node);
    if (!space) return undefined;
    out.push(space);
  }
  return out;
}

// ----- lines attached to shapes -----

type Point = [x: number, y: number];
interface LineEnd {
  at: Point;
  /** The way out of the shape it is attached to: 0 right, 1 down, 2 left, 3 up. */
  way?: number;
}

/** The place (0 to 1 across the unturned box) on the slide. */
function pointIn(b: Box, u: number, v: number): Point {
  const [x, y] = rotated((u - 0.5) * b.w * (b.flipH ? -1 : 1), (v - 0.5) * b.h * (b.flipV ? -1 : 1), b.rot);
  return [b.x + b.w / 2 + x, b.y + b.h / 2 + y];
}

function placeIn(b: Box, [px, py]: Point): Point {
  const [x, y] = rotated(px - b.x - b.w / 2, py - b.y - b.h / 2, -b.rot);
  return [b.w > 0 ? (x / b.w) * (b.flipH ? -1 : 1) + 0.5 : 0.5, b.h > 0 ? (y / b.h) * (b.flipV ? -1 : 1) + 0.5 : 0.5];
}

/** The side of the box a place belongs to, as it is turned on the slide. */
function sideOf(b: Box, u: number, v: number): number {
  const [dx, dy] = [(u - 0.5) * (b.flipH ? -1 : 1), (v - 0.5) * (b.flipV ? -1 : 1)];
  const side = Math.abs(dx) > Math.abs(dy) + 0.001 ? (dx > 0 ? 0 : 2) : dy > 0 ? 1 : 3;
  return (side + Math.round(turned(b.rot) / (FULL_TURN / 4))) % 4;
}

const boxBetween = ([ax, ay]: Point, [bx, by]: Point): Omit<Box, 'rot'> => ({ x: Math.min(ax, bx), y: Math.min(ay, by), w: Math.abs(bx - ax), h: Math.abs(by - ay), flipH: bx < ax, flipV: by < ay });

/** How far a line runs out of its shape before it turns (EMU). */
const LINE_OUT = 228600;

/** The elbow (or curve) from one end to the other: the number of its preset, the places of its corners and its box. */
function routeLine(a: LineEnd, b: LineEnd): Box & { corners: number; adj: number[] } {
  const quarter = (n: number): number => (n * FULL_TURN) / 4;
  const delta: Point = [b.at[0] - a.at[0], b.at[1] - a.at[1]];
  const ahead = (way: number): boolean => rotated(...delta, -quarter(way))[0] > 0;
  // A loose end: straight on, or around one corner.
  const across = Math.abs(delta[0]) >= Math.abs(delta[1]) ? (delta[0] < 0 ? 2 : 0) : delta[1] < 0 ? 3 : 1;
  const start = a.way ?? (b.way === undefined ? across : ahead((b.way + 2) % 4) ? (b.way + 2) % 4 : [1, 3].map((k) => (b.way! + k) % 4).find(ahead) ?? (b.way + 1) % 4);
  const end = b.way ?? (ahead(start) ? (start + 2) % 4 : [1, 3].map((k) => (start + k) % 4).find((w) => !ahead(w)) ?? (start + 1) % 4);
  // Seen from the start: it leaves to the right.
  const [vx, vy] = rotated(...delta, -quarter(start));
  const w = Math.max(Math.abs(vx), Math.abs(vx) < 1 ? 1 : 0);
  const h = Math.max(Math.abs(vy), Math.abs(vy) < 1 ? 1 : 0);
  const [flipH, flipV] = [vx < 0, vy < 0];
  const atX = (x: number): number => Math.round(((flipH ? -x : x) / w) * 100000);
  const atY = (y: number): number => Math.round(((flipV ? -y : y) / h) * 100000);
  const way = (end - start + 4) % 4;
  let corners = 3;
  let adj: number[] = [];
  if (way === 0) adj = [atX(Math.max(0, vx) + LINE_OUT)];
  else if (way === 2) {
    if (vx <= 0) [corners, adj] = [5, [atX(LINE_OUT), 50000, atX(vx - LINE_OUT)]];
  } else {
    const down = way === 1 ? 1 : -1;
    if (vx > 0 && vy * down < 0) corners = 2;
    else {
      // Between the two shapes when there is room, else around the first one.
      const across = vy * down > 0 ? vy + down * LINE_OUT : Math.abs(vy) > 2 * LINE_OUT ? vy / 2 : down * LINE_OUT;
      [corners, adj] = [4, [vx > 0 ? 50000 : atX(LINE_OUT), atY(across)]];
    }
  }
  const half = start === 2;
  const [cx, cy] = [(a.at[0] + b.at[0]) / 2, (a.at[1] + b.at[1]) / 2];
  return { corners, adj, x: cx - w / 2, y: cy - h / 2, w, h, rot: half ? 0 : quarter(start), flipH: flipH !== half, flipV: flipV !== half };
}

/** Presets with a site in the middle of each side: top, left, bottom, right. */
const SIDE_SITES = ['rect', 'roundRect', 'diamond', 'plus', 'flowChartProcess', 'flowChartAlternateProcess', 'flowChartDecision', 'flowChartTerminator', 'flowChartPredefinedProcess', 'flowChartInternalStorage'];
const OTHER_SITES: Record<string, ReadonlyArray<readonly [number, number]>> = {
  ellipse: [[0.5, 0], [0.1464, 0.1464], [0, 0.5], [0.1464, 0.8536], [0.5, 1], [0.8536, 0.8536], [1, 0.5], [0.8536, 0.1464]],
  triangle: [[0.5, 0], [0.25, 0.5], [0, 1], [0.5, 1], [1, 1], [0.75, 0.5]],
};

/** The connection sites of the presets in the order of the standard, as PowerPoint places them without own adjustments. */
const SITES: Record<string, ReadonlyArray<readonly [number, number]>> = (() => {
  const sides = [[0.5, 0], [0, 0.5], [0.5, 1], [1, 0.5]] as const;
  const out: Record<string, ReadonlyArray<readonly [number, number]>> = {};
  for (const name of SIDE_SITES) out[name] = sides;
  return Object.assign(out, OTHER_SITES);
})();

function connectionSites(xml: string, node: XNode): ReadonlyArray<readonly [number, number]> | undefined {
  if (node.name !== 'p:sp' && node.name !== 'p:pic') return undefined;
  const spPr = kid(node, 'p:spPr');
  if (kid(spPr, 'a:custGeom')) return undefined;
  const geom = kid(spPr, 'a:prstGeom');
  const prst = attrsAt(xml, geom).prst ?? 'rect';
  // Own adjustments move the sites of some shapes.
  if (geom && !SIDE_SITES.includes(prst) && [...walkNodes(geom)].some((n) => n.name === 'a:gd')) return undefined;
  return SITES[prst];
}

/** The upright box around turned boxes, in whole EMU and never flat (a group of size 0 cannot be drawn). */
function boundsOf(boxes: readonly Box[]): { x: number; y: number; w: number; h: number } {
  const sides = boxes.map((b) => {
    const a = (b.rot / 60000) * (Math.PI / 180);
    const w = Math.abs(b.w * Math.cos(a)) + Math.abs(b.h * Math.sin(a));
    const h = Math.abs(b.w * Math.sin(a)) + Math.abs(b.h * Math.cos(a));
    return { l: b.x + b.w / 2 - w / 2, t: b.y + b.h / 2 - h / 2, r: b.x + b.w / 2 + w / 2, b: b.y + b.h / 2 + h / 2 };
  });
  const x = Math.round(Math.min(...sides.map((s) => s.l)));
  const y = Math.round(Math.min(...sides.map((s) => s.t)));
  return { x, y, w: Math.max(1, Math.round(Math.max(...sides.map((s) => s.r))) - x), h: Math.max(1, Math.round(Math.max(...sides.map((s) => s.b))) - y) };
}

/** Writes boxes (each in the space it lies in) and fits the groups around them to their children again, as PowerPoint does. */
function placeShapes(shapes: SlideShapes, boxes: ReadonlyMap<ShapeEntry, Box>): Splice[] {
  const { xml, list } = shapes;
  const edits: Splice[] = [];
  const groups = new Set<ShapeEntry>();
  for (const [shape, box] of boxes) {
    edits.push(...writeBox(xml, shape.node, box));
    for (let p = shape.parent; p; p = p.parent) groups.add(p);
  }
  const now = new Map(boxes);
  // The inner groups first (they start later).
  for (const g of [...groups].sort((a, b) => b.node.start - a.node.start)) {
    const space = groupSpace(xml, g.node);
    const children = list.filter((s) => s.parent === g).map((s) => now.get(s) ?? readBox(xml, xfrmOf(s.node)));
    if (!space || children.some((b) => b === undefined)) continue; // its own box still puts the children where they are
    const inner = boundsOf(children as Box[]);
    const outer = outOfGroup(space, { ...inner, rot: 0, flipH: false, flipV: false });
    now.set(g, outer);
    const xfrm = xfrmOf(g.node)!;
    const el = new XEl(src(xml, xfrm)).remove('a:off', 'a:ext', 'a:chOff', 'a:chExt');
    el.kids.unshift(
      { name: 'a:off', xml: `<a:off x="${Math.round(outer.x)}" y="${Math.round(outer.y)}"/>` },
      { name: 'a:ext', xml: `<a:ext cx="${Math.max(1, Math.round(outer.w))}" cy="${Math.max(1, Math.round(outer.h))}"/>` },
      { name: 'a:chOff', xml: `<a:chOff x="${inner.x}" y="${inner.y}"/>` },
      { name: 'a:chExt', xml: `<a:chExt cx="${inner.w}" cy="${inner.h}"/>` },
    );
    edits.push({ start: xfrm.start, end: xfrm.end, text: el.toString() });
  }
  return edits;
}

/** Declarations (xmlns:…) a piece of XML needs when it moves from inside `node`'s parents to inside `place` of another XML. */
function lostNamespaces(xml: string, node: XNode, placeXml: string, place: XNode): Record<string, string> {
  const binding = (text: string, from: XNode | undefined, prefix: string): string | undefined => {
    for (let n = from; n; n = n.parent) {
      const uri = attrsAt(text, n)[`xmlns:${prefix}`];
      if (uri !== undefined) return uri;
    }
    return undefined;
  };
  const own = attrsAt(xml, node);
  const out: Record<string, string> = {};
  const text = src(xml, node);
  const names = [...text.matchAll(/[<\s]([A-Za-z_][\w.\-]*):[A-Za-z_]/g)].map((m) => m[1]);
  // mc:Choice Requires="p14 a14": prefixes too, and PowerPoint does not open a file where one is not declared.
  for (const m of text.matchAll(/\sRequires\s*=\s*["']([^"']*)["']/g)) names.push(...m[1].split(/\s+/).filter(Boolean));
  for (const prefix of new Set(names)) {
    if (prefix === 'xmlns' || prefix === 'xml' || own[`xmlns:${prefix}`] !== undefined) continue;
    const uri = binding(xml, node.parent, prefix);
    if (uri !== undefined && uri !== binding(placeXml, place, prefix)) out[`xmlns:${prefix}`] = uri;
  }
  return out;
}

/** `el` gets the attributes it lacks, and for each group of children the ones of `base` when it has none of the group. */
function inheritInto(el: XEl, base: string, groups: ReadonlyArray<readonly string[]>, order: readonly string[]): void {
  const from = new XEl(base);
  const own = attrsOf(el.open);
  el.attrs(Object.fromEntries(Object.entries(attrsOf(from.open)).filter(([name]) => own[name] === undefined && !name.startsWith('xmlns'))));
  for (const names of groups) {
    const more = el.get(...names) ? undefined : from.get(...names);
    if (more) el.add(more, order);
  }
}
const SPPR_GROUPS = [['a:custGeom', 'a:prstGeom'], ['a:ln'], ['a:effectLst', 'a:effectDag'], ['a:scene3d'], ['a:sp3d']];
const BODYPR_GROUPS = [['a:prstTxWarp'], ['a:noAutofit', 'a:normAutofit', 'a:spAutoFit'], ['a:scene3d'], ['a:sp3d', 'a:flatTx']];
const PPR_GROUPS = [['a:lnSpc'], ['a:spcBef'], ['a:spcAft'], ['a:buClrTx', 'a:buClr'], ['a:buSzTx', 'a:buSzPct', 'a:buSzPts'], ['a:buFontTx', 'a:buFont'], ['a:buNone', 'a:buAutoNum', 'a:buChar', 'a:buBlip'], ['a:tabLst']];
const RPR_GROUPS = [['a:ln'], FILLS, ['a:effectLst', 'a:effectDag'], ['a:highlight'], ['a:uLnTx', 'a:uLn'], ['a:uFillTx', 'a:uFill'], ['a:latin'], ['a:ea'], ['a:cs'], ['a:sym']];

/** One a:lvlNpPr that says what a chain of them says, the first one first. */
function mergedLevel(chain: readonly string[]): string {
  const el = new XEl(chain[0]);
  const run = new XEl('<a:defRPr/>');
  for (const level of chain) {
    inheritInto(el, level, PPR_GROUPS, PPR_ORDER);
    const def = new XEl(level).get('a:defRPr');
    if (def) inheritInto(run, def, RPR_GROUPS, RPR_ORDER);
  }
  return el.remove('a:defRPr').add(run.toString(), PPR_ORDER).toString();
}

const LOCK_NAMES = ['a:spLocks', 'a:cxnSpLocks', 'a:picLocks', 'a:graphicFrameLocks', 'a:grpSpLocks'];
function shapeLocks(xml: string, node: XNode): Record<string, string> {
  const props = kid(node, NV_NAMES[node.name] ?? '')?.kids.find((k) => k.name.startsWith('p:cNv') && k.name !== 'p:cNvPr');
  return attrsAt(xml, props?.kids.find((k) => LOCK_NAMES.includes(k.name)));
}
const isSet = (v: string | undefined): boolean => v === '1' || v === 'true';

// ----- animations -----

/** Nodes of p:timing that go when `match` finds a shape target (p:spTgt) in them. */
function removeAnimations(xml: string, root: XNode, match: (spTgt: XNode) => boolean, alsoBuild: (spid: string) => boolean): Splice[] {
  const timings = [...walkNodes(root)].filter((n) => n.name === 'p:timing');
  const out: Splice[] = [];
  for (const timing of timings) {
    const gone = new Set<XNode>();
    for (const target of walkNodes(timing)) {
      if (target.name !== 'p:spTgt' || !match(target)) continue;
      let effect: XNode | undefined;
      let trigger: XNode | undefined;
      let outer: XNode | undefined;
      for (let n = target.parent; n && n !== timing; n = n.parent) {
        if (/Cond$|condLst$/i.test(n.name) || n.name === 'p:cond') trigger ??= n;
        if (n.parent?.name === 'p:childTnLst' || n.parent?.name === 'p:subTnLst') {
          outer ??= n;
          if (!effect && n.name === 'p:par' && /\spreset(?:ID|Class)=/.test(xml.slice(n.start, kid(n, 'p:cTn')?.openEnd ?? n.openEnd))) effect = n;
        }
        // A sequence that starts when this shape is clicked goes as a whole.
        if (trigger && n.name === 'p:seq') effect = n;
      }
      const node = effect ?? outer;
      if (node) gone.add(node);
    }
    // Groups that became empty go too, up to the whole p:timing.
    let all = false;
    for (let changed = true; changed && gone.size > 0; ) {
      changed = false;
      for (const list of walkNodes(timing)) {
        if ((list.name !== 'p:childTnLst' && list.name !== 'p:subTnLst') || list.kids.length === 0 || !list.kids.every((k) => gone.has(k))) continue;
        let owner = list.parent;
        while (owner && owner !== timing && owner.parent?.name !== 'p:childTnLst' && owner.parent?.name !== 'p:tnLst') owner = owner.parent;
        if (!owner || owner === timing || owner.parent?.name === 'p:tnLst') {
          all = true;
        } else if (!gone.has(owner)) {
          gone.add(owner);
          changed = true;
        }
      }
    }
    if (all) {
      const alternate = timing.parent?.parent?.name === 'mc:AlternateContent' ? timing.parent.parent : timing;
      if (!out.some((s) => s.start === alternate.start)) out.push({ start: alternate.start, end: alternate.end, text: '' });
      continue;
    }
    const top = [...gone].filter((n) => {
      for (let p = n.parent; p; p = p.parent) if (gone.has(p)) return false;
      return true;
    });
    const inGone = (n: XNode): boolean => top.some((g) => n.start >= g.start && n.end <= g.end);
    const left = new Set([...walkNodes(timing)].filter((n) => n.name === 'p:spTgt' && !inGone(n)).map((n) => attrsAt(xml, n).spid ?? ''));
    const build = kid(timing, 'p:bldLst');
    const builds = build?.kids.filter((k) => alsoBuild(attrsAt(xml, k).spid ?? '') && !left.has(attrsAt(xml, k).spid ?? '')) ?? [];
    for (const n of top) out.push({ start: n.start, end: n.end, text: '' });
    if (build && builds.length > 0) {
      if (builds.length === build.kids.length) out.push({ start: build.start, end: build.end, text: '' });
      else for (const k of builds) out.push({ start: k.start, end: k.end, text: '' });
    }
  }
  return out;
}

/** Is one of the shapes animated? */
const isAnimated = (xml: string, root: XNode, ids: ReadonlySet<string>): boolean =>
  [...walkNodes(root)].some((n) => n.name === 'p:timing' && [...walkNodes(n)].some((t) => ids.has(attrsAt(xml, t).spid ?? '')));

// ----- new shapes -----

const SHAPE_NAMES: Record<PptxNewShape, string> = {
  text: 'TextBox', rect: 'Rectangle', roundRect: 'Rectangle: Rounded Corners', ellipse: 'Oval', triangle: 'Isosceles Triangle', rtTriangle: 'Right Triangle',
  diamond: 'Diamond', parallelogram: 'Parallelogram', trapezoid: 'Trapezoid', pentagon: 'Regular Pentagon', hexagon: 'Hexagon', octagon: 'Octagon', plus: 'Cross',
  heart: 'Heart', cloud: 'Cloud', star5: 'Star: 5 Points', rightArrow: 'Arrow: Right', leftArrow: 'Arrow: Left', upArrow: 'Arrow: Up', downArrow: 'Arrow: Down',
  chevron: 'Arrow: Chevron', homePlate: 'Arrow: Pentagon', wedgeRectCallout: 'Speech Bubble: Rectangle', wedgeRoundRectCallout: 'Speech Bubble: Rectangle with Corners Rounded',
  wedgeEllipseCallout: 'Speech Bubble: Oval', line: 'Straight Connector', arrow: 'Straight Arrow Connector', doubleArrow: 'Straight Arrow Connector', elbow: 'Connector: Elbow', curve: 'Connector: Curved',
};
/** The new lines and their DrawingML presets. */
const NEW_LINES: Partial<Record<PptxNewShape, string>> = { line: 'line', arrow: 'straightConnector1', doubleArrow: 'straightConnector1', elbow: 'bentConnector3', curve: 'curvedConnector3' };

function newShapeXml(op: Extract<PptxEditOp, { kind: 'shapeInsert' }>, id: number): string {
  const name = `${SHAPE_NAMES[op.type]} ${id - 1}`;
  const emu = (v: number): number => Math.round(v * EMU_PER_PT);
  const xfrm = `${withAttrs('<a:xfrm>', { flipH: op.flipH ? 1 : null, flipV: op.flipV ? 1 : null })}<a:off x="${emu(op.x)}" y="${emu(op.y)}"/><a:ext cx="${emu(op.w)}" cy="${emu(op.h)}"/></a:xfrm>`;
  const style = (line: number, fill: number, font: string): string =>
    `<p:style><a:lnRef idx="${line}"><a:schemeClr val="accent1"/></a:lnRef><a:fillRef idx="${fill}"><a:schemeClr val="accent1"/></a:fillRef>` +
    `<a:effectRef idx="0"><a:schemeClr val="accent1"/></a:effectRef><a:fontRef idx="minor"><a:schemeClr val="${font}"/></a:fontRef></p:style>`;
  const line = NEW_LINES[op.type];
  if (line) {
    const ends = `${op.type === 'doubleArrow' ? '<a:headEnd type="triangle"/>' : ''}${/arrow/i.test(op.type) ? '<a:tailEnd type="triangle"/>' : ''}`;
    return (
      `<p:cxnSp><p:nvCxnSpPr><p:cNvPr id="${id}" name="${name}"/><p:cNvCxnSpPr/><p:nvPr/></p:nvCxnSpPr><p:spPr>${xfrm}` +
      `<a:prstGeom prst="${line}"><a:avLst/></a:prstGeom><a:ln w="19050">${ends}</a:ln></p:spPr>${style(1, 0, 'tx1')}</p:cxnSp>`
    );
  }
  const box = op.type === 'text';
  const paras = (op.text ?? '')
    .split('\n')
    .map((line) => paraXml({ open: '<a:p>', pPr: box ? '' : '<a:pPr algn="ctr"/>', pieces: newPieces(line, ''), end: '' }))
    .join('');
  return (
    `<p:sp><p:nvSpPr><p:cNvPr id="${id}" name="${name}"/><p:cNvSpPr${box ? ' txBox="1"' : ''}/><p:nvPr/></p:nvSpPr>` +
    `<p:spPr>${xfrm}<a:prstGeom prst="${box ? 'rect' : op.type}"><a:avLst/></a:prstGeom>${box ? '<a:noFill/>' : ''}</p:spPr>${box ? '' : style(2, 1, 'lt1')}` +
    `<p:txBody><a:bodyPr ${box ? 'wrap="square" rtlCol="0"><a:spAutoFit/></a:bodyPr>' : 'rtlCol="0" anchor="ctr"/>'}<a:lstStyle/>${paras}</p:txBody></p:sp>`
  );
}

/** Type, extension and size (pixels) of a picture PowerPoint can hold and a browser can draw. */
function readPicture(data: Uint8Array): { type: string; ext: string; width: number; height: number } {
  const b = Buffer.from(data.buffer, data.byteOffset, data.byteLength);
  const ok = (type: string, ext: string, width: number, height: number): { type: string; ext: string; width: number; height: number } => {
    if (width > 0 && height > 0) return { type, ext, width, height };
    throw blocked('This picture is damaged.');
  };
  try {
    if (b.length > 24 && b.readUInt32BE(0) === 0x89504e47 && b.readUInt32BE(4) === 0x0d0a1a0a) return ok('image/png', 'png', b.readUInt32BE(16), b.readUInt32BE(20));
    if (b.length > 10 && /^GIF8[79]a$/.test(b.toString('latin1', 0, 6))) return ok('image/gif', 'gif', b.readUInt16LE(6), b.readUInt16LE(8));
    if (b.length > 4 && b[0] === 0xff && b[1] === 0xd8 && b[2] === 0xff) {
      let turned = false;
      for (let p = 2; p + 9 < b.length; ) {
        if (b[p] !== 0xff) throw blocked('This picture is damaged.');
        const marker = b[p + 1];
        if (marker === 0xff) {
          p++;
          continue;
        }
        // Exif orientation 5-8: shown turned by 90 degrees.
        if (marker === 0xe1 && b.toString('latin1', p + 4, p + 8) === 'Exif') turned = exifTurned(b.subarray(p + 10, p + 2 + b.readUInt16BE(p + 2)));
        if (marker >= 0xc0 && marker <= 0xcf && marker !== 0xc4 && marker !== 0xc8 && marker !== 0xcc) {
          const [h, w] = [b.readUInt16BE(p + 5), b.readUInt16BE(p + 7)];
          return ok('image/jpeg', 'jpg', turned ? h : w, turned ? w : h);
        }
        p += 2 + b.readUInt16BE(p + 2);
      }
    }
  } catch (err) {
    throw err instanceof EngineRefusal ? err : blocked('This picture is damaged.');
  }
  throw blocked('Only PNG, JPEG and GIF pictures can be inserted.');
}

function exifTurned(tiff: Buffer): boolean {
  if (tiff.length < 14) return false;
  const le = tiff.toString('latin1', 0, 2) === 'II';
  const u16 = (at: number): number => (at + 2 > tiff.length ? 0 : le ? tiff.readUInt16LE(at) : tiff.readUInt16BE(at));
  const at = le ? tiff.readUInt32LE(4) : tiff.readUInt32BE(4);
  for (let i = 0, n = u16(at); i < n; i++) if (u16(at + 2 + i * 12) === 0x0112) return u16(at + 2 + i * 12 + 8) >= 5;
  return false;
}

// ----- checking the ops -----

const invalid = (what: string): EngineRefusal => new EngineRefusal('invalid', `FileStudio could not read this change (${what}). Nothing was changed.`);
/** Largest coordinate / size in points (PowerPoint's largest slide is 4032 pt). */
const MAX_POINTS = 100_000;
const SCHEME_COLOR_RE = /^(?:accent[1-6]|tx[12]|bg[12]|hlink|folHlink)$/;
const AUTO_NUMBER_RE = /^(?:(?:alphaLc|alphaUc|arabic|romanLc|romanUc)(?:ParenBoth|ParenR|Period)|arabicPlain)$/;

/** Typed access to the fields of an op (engineOpShape already made it plain data). */
class OpReader {
  constructor(private readonly raw: Record<string, unknown>) {}

  has(name: string): boolean {
    return this.raw[name] !== undefined;
  }

  isString(name: string): boolean {
    return typeof this.raw[name] === 'string';
  }

  string(name: string, max = 1024): string {
    const v = this.raw[name];
    if (typeof v !== 'string' || v.length > max) throw invalid(name);
    return v;
  }

  /** Text for the file: line ends as '\n', no characters XML cannot hold. */
  text(name: string, max = 1_000_000): string {
    const v = this.string(name, max).replace(/\r\n?/g, '\n');
    if (/[\x00-\x08\x0c\x0e-\x1f\uFFFE\uFFFF]/.test(v)) throw new EngineRefusal('invalid', 'The text has control characters that cannot be saved.');
    return v;
  }

  number(name: string, min: number, max: number, integer = false): number {
    const v = this.raw[name];
    if (typeof v !== 'number' || !(v >= min && v <= max) || (integer && !Number.isInteger(v))) throw invalid(name);
    return v;
  }

  bool(name: string): boolean {
    const v = this.raw[name];
    if (typeof v !== 'boolean') throw invalid(name);
    return v;
  }

  choice<T extends string>(name: string, values: readonly T[]): T {
    const v = this.raw[name];
    if (!values.includes(v as T)) throw invalid(name);
    return v as T;
  }

  object(name: string): OpReader {
    const v = this.raw[name];
    if (typeof v !== 'object' || v === null || Array.isArray(v) || v instanceof Uint8Array) throw invalid(name);
    return new OpReader(v as Record<string, unknown>);
  }

  list<T>(name: string, max: number, read: (item: unknown) => T): T[] {
    const v = this.raw[name];
    if (!Array.isArray(v) || v.length === 0 || v.length > max) throw invalid(name);
    return v.map(read);
  }

  strings(name: string): string[] {
    const out = this.list(name, 10_000, (item) => {
      if (typeof item !== 'string' || item.length > 1024) throw invalid(name);
      return item;
    });
    return [...new Set(out)];
  }

  bytes(name: string): Uint8Array {
    const v = this.raw[name];
    if (!(v instanceof Uint8Array) || v.length === 0) throw invalid(name);
    return v;
  }

  color(name: string, special?: string): PptxColor {
    const v = this.string(name, 16);
    if (v === special) return v;
    if (/^[0-9A-Fa-f]{6}$/.test(v)) return v.toUpperCase();
    if (!SCHEME_COLOR_RE.test(v)) throw invalid(name);
    return v;
  }

  /** `read` unless the field is missing (undefined) or null. */
  opt<T>(name: string, read: () => T): T | undefined {
    return this.raw[name] === undefined ? undefined : read();
  }

  nullable<T>(name: string, read: () => T): T | null | undefined {
    return this.raw[name] === undefined ? undefined : this.raw[name] === null ? null : read();
  }

  pos(name: string): PptxTextPos {
    const v = this.raw[name];
    if (!Array.isArray(v) || v.length !== 2 || !v.every((n) => Number.isInteger(n) && n >= 0)) throw invalid(name);
    return [v[0] as number, v[1] as number];
  }
}

/** Drops the undefined fields (exactly the fields that were sent). */
function defined<T extends object>(value: T): T {
  for (const key of Object.keys(value) as Array<keyof T>) if (value[key] === undefined) delete value[key];
  return value;
}

function parseTextStyle(o: OpReader): PptxTextStyle {
  return defined({
    bold: o.nullable('bold', () => o.bool('bold')),
    italic: o.nullable('italic', () => o.bool('italic')),
    underline: o.nullable('underline', () => o.bool('underline')),
    strike: o.nullable('strike', () => o.bool('strike')),
    size: o.nullable('size', () => o.number('size', 1, 4000)),
    font: o.nullable('font', () => {
      const font = o.text('font', 200).trim();
      if (!font || /[\n\v\t]/.test(font)) throw invalid('font');
      return font;
    }),
    color: o.nullable('color', () => o.color('color')),
    highlight: o.nullable('highlight', () => o.color('highlight')),
    script: o.nullable('script', () => o.number('script', -1, 1, true) as 1 | 0 | -1),
  });
}

function parseParagraphStyle(o: OpReader): PptxParagraphStyle {
  const bullet = o.nullable('bullet', (): PptxBullet => {
    if (o.isString('bullet')) return o.choice<'none'>('bullet', ['none']);
    const b = o.object('bullet');
    if (b.has('char')) {
      const char = b.text('char', 8);
      if (!char.trim() || /[\n\v\t]/.test(char)) throw invalid('bullet');
      return { char };
    }
    const number = b.string('number', 32);
    if (!AUTO_NUMBER_RE.test(number)) throw invalid('bullet');
    return defined({ number, start: b.opt('start', () => b.number('start', 1, 32767, true)) });
  });
  return defined({
    align: o.nullable('align', () => o.choice('align', ['left', 'center', 'right', 'justify'])),
    level: o.opt('level', () => o.number('level', 0, 8, true)),
    bullet,
    before: o.nullable('before', () => o.number('before', 0, 1584)),
    after: o.nullable('after', () => o.number('after', 0, 1584)),
    lineSpacing: o.nullable('lineSpacing', () => o.number('lineSpacing', 10, 1000)),
  });
}

function parseTarget(o: OpReader): PptxTextTarget {
  return defined({ slide: o.string('slide'), shape: o.string('shape', 16), cell: o.opt('cell', () => o.pos('cell')) });
}

const MAX_LINK = 2000;

function parseLink(o: OpReader): PptxLink {
  if (o.has('slide')) return { slide: o.string('slide') };
  if (o.has('jump')) return { jump: o.choice('jump', ['next', 'previous', 'first', 'last', 'end']) };
  const url = linkAddress(o.text('url', MAX_LINK));
  if (!url || url.length > 2 * MAX_LINK) throw new EngineRefusal('invalid', 'This is not a web or e-mail address. It must start with http://, https:// or mailto:.');
  return { url };
}

function parseFindQuery(o: OpReader): PptxFindQuery {
  const text = o.text('text', 1000);
  if (!text || /[\n\v\uFFFC]/.test(text)) throw invalid('text');
  return defined({ text, matchCase: o.opt('matchCase', () => o.bool('matchCase')), wholeWord: o.opt('wholeWord', () => o.bool('wholeWord')), notes: o.opt('notes', () => o.bool('notes')) });
}

const PPTX_OPS: ReadonlyArray<PptxEditOp['kind']> = [
  'text', 'format', 'paragraph', 'link', 'notes', 'commentAdd', 'commentReply', 'commentEdit', 'commentDelete',
  'slideAdd', 'slideDuplicate', 'slideImport', 'slideDelete', 'slideMove', 'slideHide', 'slideBackground', 'slideSize',
  'sectionAdd', 'sectionRename', 'sectionMove', 'sectionDelete',
  'geometry', 'shapeDelete', 'shapeDuplicate', 'shapeOrder', 'shapeInsert', 'pictureInsert', 'pictureReplace', 'altText', 'shapeStyle',
  'tableCreate', 'tableInsert', 'tableDelete', 'tableMerge', 'tableSplit', 'cellStyle', 'textAnchor', 'shapePaste', 'shapeGroup', 'shapeUngroup', 'pictureCrop', 'chartEdit', 'replaceAll',
];
const ANCHORS = { top: 't', middle: 'ctr', bottom: 'b' } as const;
const DASHES: readonly PptxDash[] = ['solid', 'sysDot', 'sysDash', 'dash', 'dashDot', 'lgDash', 'lgDashDotDot'];
const LINE_ENDS: readonly PptxLineEnd[] = ['none', 'triangle', 'arrow', 'stealth', 'diamond', 'oval'];
/** Sides of a slide in points: 1 to 56 inches (as in PowerPoint). */
const [MIN_SLIDE, MAX_SLIDE] = [72, 4032];
/** The most rows or columns of a new table (as in PowerPoint). */
const MAX_TABLE_SIDE = 75;
/** The least part of a picture that stays when it is cropped. */
const MIN_CROP = 0.01;

const parseGlue = (o: OpReader): PptxGlue => ({ shape: o.string('shape', 16), site: Math.floor(o.number('site', 0, 63)) });

function parseChartData(o: OpReader): PptxChartData {
  const line = (text: string): string => {
    if (/[\n\v\t]/.test(text)) throw invalid('data');
    return text.trim();
  };
  const categories = o.list('categories', MAX_CHART_ROWS, (item) => line(new OpReader({ item }).text('item', 1000)));
  const series = o.list('series', MAX_CHART_SERIES, (item) => {
    const s = new OpReader({ item }).object('item');
    const values = s.list('values', MAX_CHART_ROWS, (v) => {
      if (v !== null && (typeof v !== 'number' || !Number.isFinite(v))) throw invalid('values');
      return v as number | null;
    });
    if (values.length !== categories.length) throw invalid('values');
    return { name: line(s.text('name', 255)), values };
  });
  if (categories.length * series.length > MAX_CHART_CELLS) throw new EngineRefusal('invalid', `A chart can have ${MAX_CHART_CELLS} numbers here.`);
  const names = new Set(series.map((s) => s.name.toLowerCase()));
  if (names.has('')) throw new EngineRefusal('invalid', 'Every series needs a name.');
  if (names.size !== series.length) throw new EngineRefusal('invalid', 'Two series have the same name. Give each one its own.');
  return { categories, series };
}

function parsePptxOp(raw: Record<string, unknown>): PptxEditOp {
  const o = new OpReader(raw);
  const kind = o.choice('kind', PPTX_OPS);
  const slide = (): string => o.string('slide');
  const point = (name: string): number => o.number(name, -MAX_POINTS, MAX_POINTS);
  const size = (name: string): number => o.number(name, 0, MAX_POINTS);
  const flag = (r: OpReader, name: string): boolean | undefined => r.opt(name, () => r.bool(name));
  const noObject = (text: string): string => {
    if (text.includes(OBJECT_CHAR)) throw new EngineRefusal('invalid', 'The text has a character (U+FFFC) that stands for an object. It cannot be typed.');
    return text;
  };
  const was = (): string | undefined => o.opt('was', () => o.text('was'));
  const range = (): PptxCellRange => {
    const [r1, c1, r2, c2] = o.list('range', 4, (n) => {
      if (!Number.isInteger(n) || (n as number) < 0) throw invalid('range');
      return n as number;
    });
    if (c2 === undefined || r2 < r1 || c2 < c1) throw invalid('range');
    return [r1, c1, r2, c2];
  };
  const sectionName = (): string => {
    const name = o.text('name').trim();
    if (name.length > 255) throw new EngineRefusal('invalid', 'The name of a section can have 255 characters at most.');
    if (!name || /[\n\v\t]/.test(name)) throw new EngineRefusal('invalid', 'A section needs a name of one line.');
    return name;
  };
  const commentText = (): string => {
    const text = o.text('text', MAX_COMMENT).replace(/\v/g, '\n').trim();
    if (!text) throw new EngineRefusal('invalid', 'The comment has no text.');
    return text;
  };
  const author = (): string => o.text('author', 255).replace(/\s+/g, ' ').trim() || 'Author';
  switch (kind) {
    case 'text':
      if (o.has('at')) return defined({ kind, ...parseTarget(o), at: o.choice('at', ['end', 'all']), text: noObject(o.text('text')) });
      return defined({ kind, ...parseTarget(o), was: was(), from: o.pos('from'), to: o.pos('to'), text: noObject(o.text('text')), style: o.opt('style', () => parseTextStyle(o.object('style'))) });
    case 'format':
      return defined({ kind, ...parseTarget(o), was: was(), from: o.opt('from', () => o.pos('from')), to: o.opt('to', () => o.pos('to')), style: parseTextStyle(o.object('style')), clear: flag(o, 'clear') });
    case 'paragraph': {
      const index = (name: string): number | undefined => o.opt(name, () => o.number(name, 0, 1_000_000, true));
      return defined({ kind, ...parseTarget(o), was: was(), from: index('from'), to: index('to'), style: parseParagraphStyle(o.object('style')) });
    }
    case 'link': {
      const text = o.opt('text', () => noObject(o.text('text', 10_000)));
      const [from, to] = [o.opt('from', () => o.pos('from')), o.opt('to', () => o.pos('to'))];
      const link = o.nullable('link', () => parseLink(o.object('link'))) ?? null;
      if (!from !== !to || (text !== undefined && (!from || !link || !text || /[\n\v]/.test(text)))) throw invalid('link');
      return defined({ kind, ...parseTarget(o), was: was(), from, to, text, link });
    }
    case 'notes':
      return defined({ kind, slide: slide(), text: o.text('text'), was: was() });
    case 'commentAdd':
      return { kind, slide: slide(), text: commentText(), author: author() };
    case 'commentReply':
      return { kind, slide: slide(), comment: o.string('comment', 64), text: commentText(), author: author() };
    case 'commentEdit':
      return { kind, slide: slide(), comment: o.string('comment', 64), text: commentText() };
    case 'commentDelete':
      return { kind, slide: slide(), comment: o.string('comment', 64) };
    case 'slideAdd':
      return defined({ kind, after: o.nullable('after', () => o.string('after')) ?? null, layout: o.opt('layout', () => o.string('layout')) });
    case 'slideImport':
      return { kind, source: o.string('source', 64), slides: o.strings('slides'), after: o.nullable('after', () => o.string('after')) ?? null, keepLook: o.bool('keepLook') };
    case 'slideDuplicate':
    case 'slideDelete':
      return { kind, slides: o.strings('slides') };
    case 'slideMove':
      return defined({ kind, slides: o.strings('slides'), before: o.nullable('before', () => o.string('before')) ?? null, section: o.opt('section', () => o.string('section', 64)) });
    case 'sectionAdd':
      return { kind, from: o.string('from'), name: sectionName() };
    case 'sectionRename':
      return { kind, section: o.string('section', 64), name: sectionName() };
    case 'sectionMove':
      return { kind, section: o.string('section', 64), before: o.nullable('before', () => o.string('before', 64)) ?? null };
    case 'sectionDelete': {
      const section = o.nullable('section', () => o.string('section', 64)) ?? null;
      const withSlides = o.bool('slides');
      if (section === null && withSlides) throw invalid('slides');
      return { kind, section, slides: withSlides };
    }
    case 'slideHide':
      return { kind, slides: o.strings('slides'), hidden: o.bool('hidden') };
    case 'slideSize':
      return { kind, width: o.number('width', MIN_SLIDE, MAX_SLIDE), height: o.number('height', MIN_SLIDE, MAX_SLIDE), scale: o.bool('scale') };
    case 'slideBackground':
      return { kind, slides: o.strings('slides'), color: o.nullable('color', () => o.color('color')) ?? null };
    case 'geometry':
      return {
        kind,
        slide: slide(),
        items: o.list('items', 10_000, (item) => {
          const i = new OpReader({ item }).object('item');
          const opt = (name: string, min: number, max: number): number | undefined => i.opt(name, () => i.number(name, min, max));
          return defined({
            shape: i.string('shape', 16),
            x: opt('x', -MAX_POINTS, MAX_POINTS),
            y: opt('y', -MAX_POINTS, MAX_POINTS),
            w: opt('w', 0, MAX_POINTS),
            h: opt('h', 0, MAX_POINTS),
            rot: opt('rot', -36000, 36000),
            flipH: flag(i, 'flipH'),
            flipV: flag(i, 'flipV'),
            start: i.nullable('start', () => parseGlue(i.object('start'))),
            end: i.nullable('end', () => parseGlue(i.object('end'))),
          });
        }),
      };
    case 'shapeDelete':
      return { kind, slide: slide(), shapes: o.strings('shapes') };
    case 'shapeDuplicate':
      return { kind, slide: slide(), shapes: o.strings('shapes'), dx: point('dx'), dy: point('dy') };
    case 'shapeOrder':
      return { kind, slide: slide(), shapes: o.strings('shapes'), to: o.choice('to', ['front', 'back', 'forward', 'backward']) };
    case 'shapeInsert':
      return defined({
        kind,
        slide: slide(),
        type: o.choice('type', Object.keys(SHAPE_NAMES) as PptxNewShape[]),
        x: point('x'), y: point('y'), w: size('w'), h: size('h'),
        flipH: flag(o, 'flipH'),
        flipV: flag(o, 'flipV'),
        text: o.opt('text', () => noObject(o.text('text'))),
        start: o.opt('start', () => parseGlue(o.object('start'))),
        end: o.opt('end', () => parseGlue(o.object('end'))),
      });
    case 'pictureInsert':
      return defined({ kind, slide: slide(), data: o.bytes('data'), x: point('x'), y: point('y'), w: size('w'), h: size('h'), alt: o.opt('alt', () => o.text('alt', 10_000)) });
    case 'pictureReplace':
      return { kind, slide: slide(), shape: o.string('shape', 16), data: o.bytes('data') };
    case 'altText':
      return { kind, slide: slide(), shape: o.string('shape', 16), text: o.text('text', 10_000).replace(/\v/g, '\n') };
    case 'shapeStyle':
      return defined({
        kind,
        slide: slide(),
        shapes: o.strings('shapes'),
        fill: o.nullable('fill', () => o.color('fill', 'none')),
        line: o.nullable('line', () => o.color('line', 'none')),
        lineWidth: o.opt('lineWidth', () => o.number('lineWidth', 0, 1584)),
        dash: o.opt('dash', () => o.choice('dash', DASHES)),
        startEnd: o.opt('startEnd', () => o.choice('startEnd', LINE_ENDS)),
        tailEnd: o.opt('tailEnd', () => o.choice('tailEnd', LINE_ENDS)),
        shadow: o.opt('shadow', () => o.choice('shadow', ['none', 'bottomRight', 'bottom', 'bottomLeft', 'center'])),
        transparency: o.opt('transparency', () => o.number('transparency', 0, 100)),
        lineTransparency: o.opt('lineTransparency', () => o.number('lineTransparency', 0, 100)),
      });
    case 'tableCreate': {
      const count = (name: string): number => o.number(name, 1, MAX_TABLE_SIDE, true);
      return { kind, slide: slide(), rows: count('rows'), columns: count('columns'), x: point('x'), y: point('y'), w: o.number('w', 1, MAX_POINTS), h: o.number('h', 1, MAX_POINTS) };
    }
    case 'tableInsert':
      return { kind, slide: slide(), shape: o.string('shape', 16), what: o.choice('what', ['row', 'column']), at: o.number('at', 0, 10_000, true) };
    case 'tableDelete':
      return { kind, slide: slide(), shape: o.string('shape', 16), what: o.choice('what', ['row', 'column']), at: o.number('at', 0, 10_000, true), count: o.number('count', 1, 10_000, true) };
    case 'tableMerge':
      return { kind, slide: slide(), shape: o.string('shape', 16), range: range() };
    case 'tableSplit':
      return { kind, slide: slide(), shape: o.string('shape', 16), cell: o.pos('cell'), into: o.choice('into', ['rows', 'columns']) };
    case 'cellStyle':
      return defined({
        kind,
        slide: slide(),
        shape: o.string('shape', 16),
        range: range(),
        fill: o.nullable('fill', () => o.color('fill', 'none')),
        anchor: o.opt('anchor', () => o.choice('anchor', ['top', 'middle', 'bottom'])),
      });
    case 'textAnchor':
      return { kind, slide: slide(), shapes: o.strings('shapes'), anchor: o.choice('anchor', ['top', 'middle', 'bottom']) };
    case 'shapePaste':
      return { kind, slide: slide(), clip: o.string('clip', 64), dx: point('dx'), dy: point('dy') };
    case 'shapeGroup':
    case 'shapeUngroup':
      return { kind, slide: slide(), shapes: o.strings('shapes') };
    case 'pictureCrop': {
      const crop = o.nullable('crop', () => {
        const c = o.object('crop');
        const side = (name: string): number | undefined => c.opt(name, () => c.number(name, 0, 1 - MIN_CROP));
        return defined({ l: side('l'), t: side('t'), r: side('r'), b: side('b') });
      });
      return { kind, slide: slide(), shape: o.string('shape', 16), crop: crop ?? null };
    }
    case 'chartEdit':
      return defined({
        kind,
        slide: slide(),
        shape: o.string('shape', 16),
        title: o.nullable('title', () => o.text('title', 1000).replace(/[\n\v\t]+/g, ' ')),
        type: o.opt('type', () => o.choice('type', Object.keys(CHART_TYPES) as PptxChartType[])),
        data: o.opt('data', () => parseChartData(o.object('data'))),
      });
    case 'replaceAll':
      return { kind, query: parseFindQuery(o.object('query')), text: noObject(o.text('text')).replace(/\n/g, '\v') };
  }
}

// ----- charts -----

const CHART_NS = 'http://schemas.openxmlformats.org/drawingml/2006/chart';
/** The kinds of charts that can be changed into each other: plot element, direction, grouping. */
const CHART_TYPES: Record<PptxChartType, readonly [plot: string, grouping?: string, dir?: string]> = {
  column: ['c:barChart', 'clustered', 'col'],
  columnStacked: ['c:barChart', 'stacked', 'col'],
  bar: ['c:barChart', 'clustered', 'bar'],
  barStacked: ['c:barChart', 'stacked', 'bar'],
  line: ['c:lineChart', 'standard'],
  area: ['c:areaChart', 'standard'],
  areaStacked: ['c:areaChart', 'stacked'],
  pie: ['c:pieChart'],
  doughnut: ['c:doughnutChart'],
};
const CHART_AXES = ['c:catAx', 'c:valAx', 'c:dateAx', 'c:serAx'];
const SER_ORDER = ['c:idx', 'c:order', 'c:tx', 'c:spPr', 'c:invertIfNegative', 'c:pictureOptions', 'c:marker', 'c:explosion', 'c:dPt', 'c:dLbls', 'c:trendline', 'c:errBars', 'c:cat', 'c:val', 'c:smooth', 'c:shape', 'c:extLst'];
const MAX_CHART_ROWS = 500;
const MAX_CHART_SERIES = 50;
const MAX_CHART_CELLS = 3000;
const IN_POWERPOINT = 'Change the numbers in PowerPoint.';

/** Cells of the workbook a chart takes something from. */
interface ChartRef {
  /** The sheet as the formula writes it, with '!'. */
  prefix: string;
  sheet: string;
  c1: number;
  r1: number;
  c2: number;
  r2: number;
}

interface ChartCache {
  ref?: ChartRef;
  numeric: boolean;
  format?: string;
  points: Map<number, string>;
}

interface ChartSeriesNode {
  node: XNode;
  name: ChartCache;
  cat: ChartCache;
  val: ChartCache;
}

interface ChartModel {
  part: string;
  xml: string;
  root: XNode;
  chart: XNode;
  plotArea: XNode;
  plots: XNode[];
  series: ChartSeriesNode[];
}

const columnNumber = (letters: string): number => [...letters].reduce((n, c) => n * 26 + c.charCodeAt(0) - 64, 0);
const columnLetters = (n: number): string => (n > 26 ? columnLetters(Math.floor((n - 1) / 26)) : '') + String.fromCharCode(65 + ((n - 1) % 26));
const range = (c1: number, r1: number, c2: number, r2: number, fixed = '$'): string => {
  const at = (c: number, r: number): string => `${fixed}${columnLetters(c)}${fixed}${r}`;
  return c1 === c2 && r1 === r2 ? at(c1, r1) : `${at(c1, r1)}:${at(c2, r2)}`;
};

function readChartRef(formula: string): ChartRef | undefined {
  const m = /^((?:'((?:[^']|'')+)'|([^'!:(),\s]+))!)\$?([A-Z]{1,3})\$?(\d{1,7})(?::\$?([A-Z]{1,3})\$?(\d{1,7}))?$/.exec(formula.trim());
  if (!m) return undefined;
  const [c1, r1] = [columnNumber(m[4]), Number(m[5])];
  return { prefix: m[1], sheet: m[2] ? m[2].replace(/''/g, "'") : m[3], c1, r1, c2: m[6] ? columnNumber(m[6]) : c1, r2: m[7] ? Number(m[7]) : r1 };
}

/** c:tx, c:cat or c:val: where it comes from and what the chart shows. */
function readChartCache(xml: string, node: XNode | undefined): ChartCache {
  const ref = node?.kids.find((k) => k.name === 'c:strRef' || k.name === 'c:numRef');
  const f = kid(ref, 'c:f');
  const cache = ref?.kids.find((k) => k.name === 'c:strCache' || k.name === 'c:numCache');
  const inner = (n: XNode | undefined): string => (n ? decodeXml(xml.slice(n.openEnd, n.closeStart)) : '');
  const format = inner(kid(cache, 'c:formatCode'));
  return {
    ...(f ? { ref: readChartRef(inner(f)) } : {}),
    numeric: ref?.name === 'c:numRef',
    ...(format ? { format } : {}),
    points: new Map((cache?.kids ?? []).filter((k) => k.name === 'c:pt').map((k) => [Number(attrsAt(xml, k).idx), inner(kid(k, 'c:v'))])),
  };
}

function readChartModel(part: string, xml: string, root: XNode): ChartModel | undefined {
  const chart = kid(root, 'c:chart');
  const plotArea = kid(chart, 'c:plotArea');
  if (root.name !== 'c:chartSpace' || attrsAt(xml, root)['xmlns:c'] !== CHART_NS || !chart || !plotArea) return undefined;
  const plots = plotArea.kids.filter((k) => /^c:\w+Chart$/.test(k.name));
  const series = plots.flatMap((p) => p.kids.filter((k) => k.name === 'c:ser')).map((node) => ({
    node,
    name: readChartCache(xml, kid(node, 'c:tx')),
    cat: readChartCache(xml, kid(node, 'c:cat')),
    val: readChartCache(xml, kid(node, 'c:val')),
  }));
  return { part, xml, root, chart, plotArea, plots, series };
}

const valueAt = (xml: string, node: XNode | undefined, name: string): string | undefined => attrsAt(xml, kid(node, name)).val;

function chartType({ xml, plots }: ChartModel): PptxChartType | null {
  if (plots.length !== 1) return null;
  const [plot] = plots;
  const grouping = valueAt(xml, plot, 'c:grouping') ?? (plot.name === 'c:barChart' ? 'clustered' : 'standard');
  return (Object.keys(CHART_TYPES) as PptxChartType[]).find((type) => {
    const [name, group, dir] = CHART_TYPES[type];
    return name === plot.name && (!group || group === grouping) && (!dir || dir === (valueAt(xml, plot, 'c:barDir') ?? 'col'));
  }) ?? null;
}

/** Why the kind of the chart cannot be changed without a loss. */
function chartTypeLock({ xml, plots, series }: ChartModel): string | undefined {
  if (plots.length !== 1) return 'This chart has more than one kind of chart in it. Its type stays.';
  if (!Object.values(CHART_TYPES).some(([name]) => name === plots[0].name)) return 'This kind of chart (3D, scatter, radar, …) keeps its type here.';
  if (kid(kid(plots[0].parent, 'c:dateAx'), 'c:axId')) return 'This chart has a date axis. Its type stays.';
  if (series.some((s) => s.node.kids.some((k) => k.name === 'c:trendline' || k.name === 'c:errBars'))) return 'This chart has trend lines or error bars that would be lost. Its type stays.';
  return /<c:pivotSource\b/.test(xml) ? 'This chart belongs to a pivot table. Its type stays.' : undefined;
}

/** The cells of a chart in the usual layout: names in the first row, categories in the first column, one column per series. */
interface ChartArea {
  prefix: string;
  sheet: string;
  /** The column of the categories and the row of the names. */
  col: number;
  row: number;
  rows: number;
  columns: number;
}

/** Refused with a reason when the numbers are not simple enough to be written back safely. */
function chartArea(model: ChartModel): ChartArea {
  const { xml, plots, series } = model;
  const no = (reason: string): EngineRefusal => blocked(`${reason} ${IN_POWERPOINT}`);
  if (plots.length !== 1 || !['c:barChart', 'c:lineChart', 'c:areaChart', 'c:pieChart', 'c:doughnutChart'].includes(plots[0].name)) throw no('FileStudio changes the numbers of column, bar, line, area, pie and doughnut charts only.');
  if (/<c:(?:pivotSource|multiLvlStrRef|numLit|strLit|errBars)\b|<c15:(?:filtered\w+|datalabelsRange|fullRef)\b/.test(xml)) throw no('This chart has filters, category levels, error bars or labels from cells.');
  if (series.length === 0) throw no('This chart has no numbers yet.');
  const first = series[0];
  const { ref } = first.val;
  if (!ref || !first.cat.ref) throw no('The numbers of this chart are not in the usual places of its workbook.');
  if (kid(plots[0].parent, 'c:dateAx') || (first.cat.numeric && first.cat.format && first.cat.format !== 'General')) throw no('The categories of this chart are dates or formatted numbers.');
  const area: ChartArea = { prefix: ref.prefix, sheet: ref.sheet, col: ref.c1 - 1, row: ref.r1 - 1, rows: ref.r2 - ref.r1 + 1, columns: series.length };
  const is = (r: ChartRef | undefined, c1: number, r1: number, r2: number): boolean => !!r && r.sheet === area.sheet && r.c1 === c1 && r.c2 === c1 && r.r1 === r1 && r.r2 === r2;
  const usual = area.col >= 1 && area.row >= 1 && series.every((s, i) =>
    is(s.name.ref, area.col + 1 + i, area.row, area.row) && is(s.val.ref, area.col + 1 + i, area.row + 1, area.row + area.rows) && is(s.cat.ref, area.col, area.row + 1, area.row + area.rows));
  if (!usual) throw no('The numbers of this chart are not in the usual places of its workbook.');
  if (area.rows > MAX_CHART_ROWS || area.columns > MAX_CHART_SERIES || area.rows * area.columns > MAX_CHART_CELLS) throw no('This chart has too many numbers to be changed here.');
  return area;
}

function chartData({ series }: ChartModel): PptxChartData {
  const points = (c: ChartCache): number => (c.ref ? Math.max(c.ref.r2 - c.ref.r1, c.ref.c2 - c.ref.c1) + 1 : 0);
  const count = Math.min(MAX_CHART_ROWS, Math.max(0, ...series.map((s) => Math.max(points(s.val), points(s.cat)))));
  const rows = [...Array(count).keys()];
  return {
    categories: rows.map((i) => series[0]?.cat.points.get(i) ?? ''),
    series: series.slice(0, MAX_CHART_SERIES).map((s) => ({
      name: s.name.points.get(0) ?? '',
      values: rows.map((i) => {
        const text = s.val.points.get(i);
        const value = text === undefined || text.trim() === '' ? NaN : Number(text);
        return Number.isFinite(value) ? value : null;
      }),
    })),
  };
}

/** The text of the title; null = none, undefined = the automatic one. */
function chartTitle({ xml, chart }: ChartModel): string | null | undefined {
  const title = kid(chart, 'c:title');
  if (!title) return null;
  const tx = kid(title, 'c:tx');
  if (!tx) return undefined;
  const rich = kid(tx, 'c:rich');
  return rich ? paragraphs(src(xml, rich)).join(' ') : readChartCache(xml, tx).points.get(0) ?? '';
}

function withChartTitle(model: ChartModel, text: string | null): string {
  const { xml, chart } = model;
  const old = kid(chart, 'c:title');
  const edits: Splice[] = [];
  const auto = kid(chart, 'c:autoTitleDeleted');
  const flag = `<c:autoTitleDeleted val="${text === null ? 1 : 0}"/>`;
  const flagAt = auto ? { start: auto.start, end: auto.end, text: flag } : insertInto(xml, chart, flag, chart.kids.find((k) => k !== old));
  if (text === null) {
    if (old) edits.push({ start: old.start, end: old.end, text: '' });
    return splice(xml, [...edits, flagAt]);
  }
  const rich = path(old, 'c:tx', 'c:rich');
  const p = kid(rich, 'a:p');
  const run = p && [...walkNodes(p)].find((n) => n.name === 'a:rPr');
  // An automatic title has its look in c:txPr.
  const look = kid(old, 'c:txPr');
  const pPr = src(xml, kid(p, 'a:pPr') ?? path(look, 'a:p', 'a:pPr')) || '<a:pPr><a:defRPr/></a:pPr>';
  const para = `<a:p>${pPr}<a:r>${src(xml, run) || '<a:rPr lang="en-US"/>'}<a:t>${escText(text)}</a:t></a:r></a:p>`;
  if (rich && p) {
    const all = rich.kids.filter((k) => k.name === 'a:p');
    edits.push({ start: p.start, end: all[all.length - 1].end, text: para });
  } else {
    const tx = `<c:tx><c:rich>${src(xml, kid(look, 'a:bodyPr')) || '<a:bodyPr/>'}<a:lstStyle/>${para}</c:rich></c:tx>`;
    if (look) edits.push({ start: look.start, end: look.end, text: '' });
    const oldTx = kid(old, 'c:tx');
    if (oldTx) edits.push({ start: oldTx.start, end: oldTx.end, text: tx });
    else if (old) edits.push(insertInto(xml, old, tx, old.kids[0]));
    else edits.push({ start: chart.openEnd, end: chart.openEnd, text: `<c:title>${tx}<c:overlay val="0"/></c:title>` });
  }
  return splice(xml, [...edits, flagAt]); // last: a new title at the same place stands before it
}

/** The chart with other names, categories and numbers; the look of each series stays. */
function withChartData(model: ChartModel, area: ChartArea, data: PptxChartData): string {
  const { xml, series } = model;
  const rows = data.categories.length;
  const [top, bottom] = [area.row + 1, area.row + rows];
  const points = (values: ReadonlyArray<string | number | null>): string =>
    `<c:ptCount val="${values.length}"/>${values.map((v, i) => (v === null || v === '' ? '' : `<c:pt idx="${i}"><c:v>${escText(String(v))}</c:v></c:pt>`)).join('')}`;
  const formula = (c: number, r1: number, r2: number): string => `<c:f>${escText(area.prefix + range(c, r1, c, r2))}</c:f>`;
  const strings = (c: number, r1: number, r2: number, values: readonly string[]): string => `<c:strRef>${formula(c, r1, r2)}<c:strCache>${points(values)}</c:strCache></c:strRef>`;
  const numbers = (c: number, values: ReadonlyArray<string | number | null>, format = 'General'): string =>
    `<c:numRef>${formula(c, top, bottom)}<c:numCache><c:formatCode>${escText(format)}</c:formatCode>${points(values)}</c:numCache></c:numRef>`;
  const areNumbers = numberCategories(model, data);
  const cat = `<c:cat>${areNumbers ? numbers(area.col, data.categories.map(Number)) : strings(area.col, top, bottom, data.categories)}</c:cat>`;
  const next = (name: string): number => Math.max(...series.map((s) => Number(valueAt(xml, s.node, name)) || 0));
  const [idx, order] = [next('c:idx'), next('c:order')];
  const out = data.series.map((s, i): string => {
    const base = series[Math.min(i, series.length - 1)];
    const added = i - series.length + 1;
    const el = new XEl(src(xml, base.node));
    if (added > 0) {
      el.remove('c:extLst', 'c:dPt', 'c:idx', 'c:order');
      const color = `<a:schemeClr val="accent${(i % 6) + 1}"/>`;
      for (const k of el.kids) if (k.name === 'c:spPr' || k.name === 'c:marker') k.xml = k.xml.replace(/<a:(srgbClr|schemeClr)\b[^>]*?(?:\/>|>[\s\S]*?<\/a:\1>)/g, color);
      el.add(`<c:idx val="${idx + added}"/>`, SER_ORDER).add(`<c:order val="${order + added}"/>`, SER_ORDER);
    } else {
      // Points that are not there any more.
      const isGone = (text: string): boolean => Number(firstTagAttrs(text, 'c:idx').val) >= rows;
      for (let k = el.kids.length - 1; k >= 0; k--) if (el.kids[k].name === 'c:dPt' && isGone(el.kids[k].xml)) el.kids.splice(k, 1);
      const labels = el.kids.find((k) => k.name === 'c:dLbls');
      if (labels) labels.xml = labels.xml.replace(/<c:dLbl>[\s\S]*?<\/c:dLbl>/g, (label) => (isGone(label) ? '' : label));
    }
    el.remove('c:tx', 'c:cat', 'c:val');
    el.add(`<c:tx>${strings(area.col + 1 + i, area.row, area.row, [s.name])}</c:tx>`, SER_ORDER);
    el.add(cat, SER_ORDER).add(`<c:val>${numbers(area.col + 1 + i, s.values, base.val.format)}</c:val>`, SER_ORDER);
    return el.toString();
  });
  return splice(xml, [{ start: series[0].node.start, end: series[series.length - 1].node.end, text: out.join('') }]);
}

/** The categories of the chart are numbers (years) and stay numbers: not with a text like "007", which would become 7. */
const numberCategories = ({ series }: ChartModel, data: PptxChartData): boolean =>
  series[0].cat.numeric && data.categories.every((text) => /^-?\d+(?:\.\d+)?$/.test(text) && String(Number(text)) === text);

/** The colour a series is drawn in. */
function seriesFill(xml: string, ser: XNode): string | undefined {
  const spPr = kid(ser, 'c:spPr');
  return src(xml, kid(spPr, 'a:solidFill') ?? path(spPr, 'a:ln', 'a:solidFill')) || undefined;
}

function withChartType(model: ChartModel, type: PptxChartType): string {
  const { xml, plotArea, plots, series } = model;
  const [plot] = plots;
  const [name, grouping, dir] = CHART_TYPES[type];
  const round = !grouping;
  const wasRound = !plotArea.kids.some((k) => CHART_AXES.includes(k.name));
  const labelsFor = (labels: string): string => {
    // Text of labels in a slice is often white: next to a bar or line nobody would see it.
    const text = wasRound && !round ? labels.replace(/<c:txPr>[\s\S]*?<\/c:txPr>/g, '') : labels;
    const plain = text.replace(/<c:(?:dLblPos|leaderLines|showLeaderLines)\b[^>]*?(?:\/>|>[\s\S]*?<\/c:leaderLines>)/g, '');
    if (round || !/<c:showPercent\s+val="1"/.test(plain)) return plain;
    return plain.replace(/(<c:showPercent\s+val=)"1"/g, '$1"0"').replace(/(<c:showVal\s+val=)"0"/g, '$1"1"');
  };
  const same = plot.name === name;
  const stacked = grouping === 'stacked';
  const list = series.map(({ node }, i): string => {
    const el = new XEl(src(xml, node));
    if (same) {
      // (Labels outside the end of a bar are not allowed in stacked bars.)
      if (stacked) for (const k of el.kids) if (k.name === 'c:dLbls') k.xml = labelsFor(k.xml);
      return el.toString();
    }
    const fill = (!wasRound && seriesFill(xml, node)) || solidFill(`accent${(i % 6) + 1}`);
    el.remove('c:spPr', 'c:invertIfNegative', 'c:pictureOptions', 'c:marker', 'c:explosion', 'c:dPt', 'c:smooth', 'c:shape', 'c:extLst');
    for (const k of el.kids) if (k.name === 'c:dLbls') k.xml = labelsFor(k.xml);
    if (name === 'c:lineChart') {
      el.add(`<c:spPr><a:ln w="28575" cap="rnd">${fill}<a:round/></a:ln></c:spPr>`, SER_ORDER).add('<c:marker><c:symbol val="none"/></c:marker>', SER_ORDER).add('<c:smooth val="0"/>', SER_ORDER);
    } else if (!round) {
      el.add(`<c:spPr>${fill}</c:spPr>`, SER_ORDER);
      if (name === 'c:barChart') el.add('<c:invertIfNegative val="0"/>', SER_ORDER);
    }
    return el.toString();
  });
  const labels = kid(plot, 'c:dLbls');
  const ids = plot.kids.filter((k) => k.name === 'c:axId').map((k) => attrsAt(xml, k).val);
  const [catId, valId] = ids.length >= 2 ? ids : ['500000001', '500000002'];
  const gap = valueAt(xml, plot, 'c:gapWidth') ?? '150';
  const overlap = stacked ? '100' : valueAt(xml, plot, 'c:grouping') === 'clustered' ? valueAt(xml, plot, 'c:overlap') : undefined;
  const made =
    `<${name}>${dir ? `<c:barDir val="${dir}"/>` : ''}${grouping ? `<c:grouping val="${grouping}"/>` : ''}<c:varyColors val="${round ? 1 : 0}"/>${list.join('')}${labels ? labelsFor(src(xml, labels)) : ''}` +
    (name === 'c:barChart' ? `<c:gapWidth val="${gap}"/>${overlap ? `<c:overlap val="${overlap}"/>` : ''}` : '') +
    (name === 'c:lineChart' ? '<c:marker val="1"/>' : '') +
    (round ? `<c:firstSliceAng val="0"/>${name === 'c:doughnutChart' ? '<c:holeSize val="50"/>' : ''}` : `<c:axId val="${catId}"/><c:axId val="${valId}"/>`) +
    `</${name}>`;
  const edits: Splice[] = [{ start: plot.start, end: plot.end, text: made }];
  const flat = dir === 'bar';
  const between = name === 'c:areaChart' ? 'midCat' : 'between';
  const axes = plotArea.kids.filter((k) => CHART_AXES.includes(k.name));
  if (round) edits.push(...axes.map((k) => ({ start: k.start, end: k.end, text: '' })));
  else if (axes.length === 0) {
    const axis = (kind: string, id: string, other: string, pos: string, more: string, rest: string): string =>
      `<c:${kind}><c:axId val="${id}"/><c:scaling><c:orientation val="minMax"/></c:scaling><c:delete val="0"/><c:axPos val="${pos}"/>${more}<c:numFmt formatCode="General" sourceLinked="1"/>` +
      `<c:majorTickMark val="none"/><c:minorTickMark val="none"/><c:tickLblPos val="nextTo"/><c:spPr><a:ln w="9525"><a:solidFill><a:srgbClr val="D9D9D9"/></a:solidFill></a:ln></c:spPr><c:crossAx val="${other}"/><c:crosses val="autoZero"/>${rest}</c:${kind}>`;
    edits[0].text +=
      axis('catAx', catId, valId, flat ? 'l' : 'b', '', '<c:auto val="1"/><c:lblAlgn val="ctr"/><c:lblOffset val="100"/><c:noMultiLvlLbl val="0"/>') +
      axis('valAx', valId, catId, flat ? 'b' : 'l', '<c:majorGridlines><c:spPr><a:ln w="9525"><a:solidFill><a:srgbClr val="D9D9D9"/></a:solidFill></a:ln></c:spPr></c:majorGridlines>', `<c:crossBetween val="${between}"/>`);
  } else {
    const wasFlat = valueAt(xml, plot, 'c:barDir') === 'bar';
    const turn: Record<string, string> = { l: 'b', b: 'l', r: 't', t: 'r' };
    for (const ax of axes) {
      const pos = kid(ax, 'c:axPos');
      const old = attrsAt(xml, pos).val;
      if (pos && flat !== wasFlat) edits.push({ start: pos.start, end: pos.end, text: `<c:axPos val="${turn[old] ?? old}"/>` });
      const cross = kid(ax, 'c:crossBetween');
      if (cross && !same) edits.push({ start: cross.start, end: cross.end, text: `<c:crossBetween val="${between}"/>` });
    }
  }
  return splice(xml, edits);
}

// ----- the workbook of a chart -----

interface ChartSheet {
  zip: ZipPackage;
  /** Part name of the sheet, its text and the shared strings. */
  part: string;
  xml: string;
  root: XNode;
  strings: string[];
  table?: { part: string; xml: string; root: XNode };
}

type CellValue = string | number | null;

const xlsxText = async (zip: ZipPackage, name: string): Promise<string | undefined> => {
  const entry = zip.get(name);
  return entry && deckDecoder.decode(await readEntry(zip, entry));
};

/** Text of a string item (a:si / is): its runs together, without the phonetic ones. */
const itemText = (xml: string, node: XNode): string =>
  node.kids.flatMap((k) => (k.name === 't' ? [k] : k.name === 'r' ? k.kids.filter((x) => x.name === 't') : [])).map((t) => decodeXml(xml.slice(t.openEnd, t.closeStart))).join('');

async function openChartSheet(data: Uint8Array, area: ChartArea): Promise<ChartSheet> {
  const no = (reason: string): EngineRefusal => blocked(`${reason} ${IN_POWERPOINT}`);
  try {
    const zip = parseZip(data);
    if (zip.entries.some((e) => /^_xmlsignatures\/|vbaproject\.bin$/i.test(e.name))) throw no('The workbook of this chart has macros or a signature.');
    const book = (await xlsxText(zip, 'xl/workbook.xml')) ?? '';
    const rels = readRels('xl/workbook.xml', (await xlsxText(zip, 'xl/_rels/workbook.xml.rels')) ?? '');
    const sheet = [...book.matchAll(/<sheet\s[^>]*>/g)].map((m) => attrsOf(m[0])).find((a) => a.name === area.sheet);
    const part = sheet && rels.find((r) => r.id === sheet['r:id'] && r.type === 'worksheet')?.target;
    const xml = part && (await xlsxText(zip, part));
    if (!part || !xml) throw no('The sheet with the numbers is not in the workbook of this chart.');
    const root = parseXmlTree(xml);
    if (root.name !== 'worksheet' || !kid(root, 'sheetData')) throw no('The workbook of this chart is written in a way FileStudio does not change.');
    for (const e of zip.entries) {
      if (/^xl\/worksheets\/[^/]+\.xml$/i.test(e.name) && /<f[\s>/]/.test((await xlsxText(zip, e.name)) ?? '')) throw no('The workbook of this chart has formulas.');
    }
    if (kid(root, 'mergeCells')) throw no('The sheet with the numbers has merged cells.');
    const shared = await xlsxText(zip, 'xl/sharedStrings.xml');
    const strings = shared ? parseXmlTree(shared).kids.filter((k) => k.name === 'si').map((k) => itemText(shared, k)) : [];
    const slash = part.lastIndexOf('/');
    const tables = readRels(part, (await xlsxText(zip, `${part.slice(0, slash)}/_rels${part.slice(slash)}.rels`)) ?? '').filter((r) => r.type === 'table');
    let table: ChartSheet['table'];
    if (tables.length > 0) {
      const tableXml = await xlsxText(zip, tables[0].target);
      const tableRoot = tableXml ? parseXmlTree(tableXml) : undefined;
      const a = attrsAt(tableXml ?? '', tableRoot);
      if (tables.length > 1 || !tableXml || tableRoot?.name !== 'table' || a.ref !== range(area.col, area.row, area.col + area.columns, area.row + area.rows, '') || (a.headerRowCount ?? '1') !== '1' || Number(a.totalsRowCount) > 0) {
        throw no('The table in the workbook of this chart has other cells than the chart.');
      }
      if (kid(tableRoot, 'sortState') || kid(tableRoot, 'autoFilter')?.kids.some((k) => k.kids.length > 0)) throw no('The table in the workbook of this chart is sorted or filtered.');
      table = { part: tables[0].target, xml: tableXml, root: tableRoot };
    }
    return { zip, part, xml, root, strings, ...(table ? { table } : {}) };
  } catch (err) {
    if (err instanceof EngineRefusal) throw err;
    throw no('The workbook of this chart could not be read.');
  }
}

/** The cells of a sheet by row and column. */
function chartCells({ xml, root, strings }: ChartSheet): { rows: Map<number, XNode>; cells: Map<string, XNode>; value(r: number, c: number): CellValue } {
  const rows = new Map<number, XNode>();
  const cells = new Map<string, XNode>();
  for (const row of kid(root, 'sheetData')!.kids) {
    const r = Number(attrsAt(xml, row).r);
    if (!(r > 0)) throw blocked(`The workbook of this chart is written in a way FileStudio does not change. ${IN_POWERPOINT}`);
    rows.set(r, row);
    for (const cell of row.kids) {
      const ref = attrsAt(xml, cell).r;
      if (!ref) throw blocked(`The workbook of this chart is written in a way FileStudio does not change. ${IN_POWERPOINT}`);
      cells.set(`${r} ${columnNumber(ref.replace(/\d+$/, ''))}`, cell);
    }
  }
  return {
    rows,
    cells,
    value: (r, c) => {
      const cell = cells.get(`${r} ${c}`);
      if (!cell) return null;
      const v = kid(cell, 'v');
      const text = v ? decodeXml(xml.slice(v.openEnd, v.closeStart)) : '';
      const { t } = attrsAt(xml, cell);
      if (t === 'inlineStr') return itemText(xml, kid(cell, 'is') ?? cell);
      if (!v) return null;
      return t === 's' ? strings[Number(text)] ?? '' : t && t !== 'n' ? text : Number(text);
    },
  };
}

const chartValues = (data: PptxChartData): CellValue[][] => [
  [null, ...data.series.map((s) => s.name)],
  ...data.categories.map((name, i): CellValue[] => [name || null, ...data.series.map((s) => s.values[i])]),
];

const sameCell = (a: CellValue, b: CellValue): boolean =>
  a === b || (a ?? '') === (b ?? '') || (typeof a === 'number' && typeof b === 'number' ? Math.abs(a - b) <= Math.abs(a) * 1e-12 : typeof a !== typeof b && a !== null && b !== null && String(a) === String(b));

/** The chart shows what is in the workbook: only then its numbers can be offered for a change. */
function checkChartSheet(sheet: ChartSheet, area: ChartArea, data: PptxChartData): void {
  const { value } = chartCells(sheet);
  const differs = chartValues(data).some((row, i) => row.some((v, j) => (i > 0 || j > 0) && !sameCell(v, value(area.row + i, area.col + j))));
  if (differs) throw blocked(`The chart shows other numbers than its workbook. ${IN_POWERPOINT}`);
}

/** The workbook with the new names, categories (`areNumbers`: as numbers) and numbers. */
async function withSheetData(sheet: ChartSheet, area: ChartArea, data: PptxChartData, areNumbers: boolean): Promise<Uint8Array> {
  const { xml, root } = sheet;
  const { rows, cells, value } = chartCells(sheet);
  const want = chartValues(data);
  const height = Math.max(want.length, area.rows + 1);
  const width = Math.max(want[0].length, area.columns + 1);
  const edits: Splice[] = [];
  const sheetData = kid(root, 'sheetData')!;
  const styleOf = (r: number, c: number): string | undefined => {
    const own = cells.get(`${r} ${c}`) ?? cells.get(`${Math.min(r, area.row + area.rows)} ${Math.min(c, area.col + area.columns)}`);
    return own && attrsAt(xml, own).s;
  };
  for (let i = 0; i < height; i++) {
    const r = area.row + i;
    const row = rows.get(r);
    const added: Array<{ c: number; text: string }> = [];
    for (let j = i === 0 ? 1 : 0; j < width; j++) {
      const c = area.col + j;
      const cell = cells.get(`${r} ${c}`);
      const now = value(r, c);
      const wanted = want[i]?.[j] ?? null;
      const next = areNumbers && i > 0 && j === 0 && wanted !== null ? Number(wanted) : wanted;
      const isNew = i > area.rows || j > area.columns;
      if (isNew && now !== null && now !== '') throw blocked(`The sheet of this chart has other cells where the new numbers would go. ${IN_POWERPOINT}`);
      // (A number as a name, a year, stays as it is.)
      if (next === null ? now === null : now === next || (typeof now === 'number' && String(now) === next)) continue;
      const open = withAttrs('<c>', { r: `${columnLetters(c)}${r}`, s: styleOf(r, c), t: typeof next === 'string' ? 'inlineStr' : undefined });
      const text = next === null ? `${open.slice(0, -1)}/>` : `${open}${typeof next === 'string' ? `<is><t xml:space="preserve">${escText(next)}</t></is>` : `<v>${next}</v>`}</c>`;
      if (cell) edits.push({ start: cell.start, end: cell.end, text });
      else if (next !== null) added.push({ c, text });
    }
    if (added.length === 0) continue;
    if (!row) {
      const before = [...rows].filter(([n]) => n > r).sort(([a], [b]) => a - b)[0]?.[1];
      edits.push(insertInto(xml, sheetData, `<row r="${r}">${added.map((x) => x.text).join('')}</row>`, before));
      continue;
    }
    const columnOf = (cell: XNode): number => columnNumber(attrsAt(xml, cell).r.replace(/\d+$/, ''));
    if (isSelfClosed(row)) edits.push({ start: row.start, end: row.end, text: `${withAttrs(`${openTagBody(src(xml, row))}>`, { spans: null })}${added.map((x) => x.text).join('')}</row>` });
    else {
      edits.push({ start: row.start, end: row.openEnd, text: withAttrs(xml.slice(row.start, row.openEnd), { spans: null }) });
      const places = new Map<XNode | undefined, string>();
      for (const { c, text } of added) {
        const before = row.kids.find((k) => columnOf(k) > c);
        places.set(before, (places.get(before) ?? '') + text);
      }
      for (const [before, text] of places) edits.push(insertInto(xml, row, text, before));
    }
  }
  const [right, bottom] = [area.col + want[0].length - 1, area.row + want.length - 1];
  const dimension = kid(root, 'dimension');
  const old = dimension && readChartRef(`x!${attrsAt(xml, dimension).ref}`);
  if (dimension && old && (old.c2 < right || old.r2 < bottom)) {
    edits.push({ start: dimension.start, end: dimension.openEnd, text: withAttrs(xml.slice(dimension.start, dimension.openEnd), { ref: range(old.c1, old.r1, Math.max(old.c2, right), Math.max(old.r2, bottom), '') }) });
  }
  const changes = new Map<string, readonly Uint8Array[]>();
  if (edits.length > 0) changes.set(sheet.part, [Buffer.from(splice(xml, edits), 'utf8')]);
  if (sheet.table) {
    const { table } = sheet;
    const ref = range(area.col, area.row, right, bottom, '');
    const columns = kid(table.root, 'tableColumns')!;
    const have = columns.kids.filter((k) => k.name === 'tableColumn');
    const corner = attrsAt(table.xml, have[0]).name ?? '';
    if (data.series.some((s) => s.name.toLowerCase() === corner.toLowerCase())) throw blocked(`The name "${corner}" is used for the categories already. Choose another name.`);
    let id = Math.max(...have.map((k) => Number(attrsAt(table.xml, k).id) || 0));
    const list = data.series.map((s, i) => {
      const own = have[i + 1];
      return own ? `${withAttrs(table.xml.slice(own.start, own.openEnd), { name: s.name })}${table.xml.slice(own.openEnd, own.end)}` : withAttrs('<tableColumn/>', { id: ++id, name: s.name });
    });
    const filter = kid(table.root, 'autoFilter');
    const tableEdits: Splice[] = [
      { start: table.root.start, end: table.root.openEnd, text: withAttrs(table.xml.slice(table.root.start, table.root.openEnd), { ref }) },
      { start: columns.start, end: columns.end, text: `<tableColumns count="${list.length + 1}">${src(table.xml, have[0])}${list.join('')}</tableColumns>` },
      ...(filter ? [{ start: filter.start, end: filter.openEnd, text: withAttrs(table.xml.slice(filter.start, filter.openEnd), { ref }) }] : []),
      ...(filter?.kids ?? []).filter((k) => Number(attrsAt(table.xml, k).colId) > list.length).map((k) => ({ start: k.start, end: k.end, text: '' })),
    ];
    const next = splice(table.xml, tableEdits);
    if (next !== table.xml) changes.set(table.part, [Buffer.from(next, 'utf8')]);
  }
  return changes.size > 0 ? (await writeZip(sheet.zip, changes)).bytes : sheet.zip.buf;
}

// ----- the engine -----

interface DeckSlideRef {
  /** Real part name = the slide's id. */
  part: string;
  /** p:sldId/@id. */
  id: string;
  rid: string;
  node: XNode;
}

interface NewSelection {
  slide: string;
  shapes: string[];
}

const SLIDE_GONE = 'This slide is not in the presentation any more. Nothing was changed.';
const SHAPE_GONE = 'This object is not on the slide any more. Nothing was changed.';
const IN_GROUP = 'This object is part of a group. Copy, delete or order the whole group instead, or ungroup it.';
const CLIP_GONE = 'The copied objects are not there any more. Copy them again: objects can be pasted only in the presentation they were copied from, while it is open.';
const NOT_COPIED = 'FileStudio keeps this object as it is. It cannot be copied here.';

class PptxEditEngine implements EditEngine<PptxEditOp, PptxEditChange> {
  readonly ops = PPTX_OPS;
  private readonly outlineCache = new Map<string, { xml: string; notes: string; comments: string; info: { title: string; hidden: boolean; hasNotes: boolean; comments?: number; locked?: string } }>();
  private readonly masterCache = new Map<string, { xml: string; info: MasterInfo; fonts: { major: string; minor: string } }>();
  private lastSlides = '';
  private lastSections = '';
  private lastSize = '';
  /** What was copied last: the presentation as it was then, so a cut object can still be pasted. `shared`: its pictures that were put back. */
  private clip?: { id: string; parts: DeckParts; slide: string; shapes: string[]; shared: Map<string, string> };
  /** The presentation slides are taken from. */
  private source?: { id: string; parts: DeckParts };
  /** The file as it was opened. */
  private readonly original: DeckParts;

  constructor(
    private readonly parts: DeckParts,
    private readonly base: Uint8Array,
  ) {
    this.original = new DeckParts(parts.zip, parts.baseTexts);
    this.lastSlides = JSON.stringify(this.slideList());
    this.lastSections = JSON.stringify(this.sectionList());
    this.lastSize = JSON.stringify(this.size());
  }

  /** The size of the slides in points. */
  private size(): { width: number; height: number } {
    const size = attrsAt(this.text(PRESENTATION), kid(this.parts.tree(PRESENTATION), 'p:sldSz'));
    return { width: (Number(size.cx) || 9144000) / EMU_PER_PT, height: (Number(size.cy) || 6858000) / EMU_PER_PT };
  }

  parse(raw: Record<string, unknown>): PptxEditOp {
    return parsePptxOp(raw);
  }

  rebases(op: PptxEditOp): boolean {
    return 'was' in op || (op.kind === 'text' && 'at' in op && !op.cell);
  }

  async apply(op: PptxEditOp): Promise<EngineStep<PptxEditChange> | null> {
    const before = new Map(this.parts.over);
    try {
      const done = await this.run(op);
      this.writeIds(before);
      const parts = this.parts.diff(before);
      if (parts.length === 0) {
        this.parts.reset(before);
        return null;
      }
      this.checkEdited(parts);
      const undo: PptxUndo = { parts, ...(done.select ? { select: done.select } : {}) };
      return { label: done.label, change: this.changeOf(undo, 'redo'), undo };
    } catch (err) {
      this.parts.reset(before);
      throw err;
    }
  }

  undo(step: EngineStep<PptxEditChange>): PptxEditChange {
    return this.replay(step, 'undo');
  }

  redo(step: EngineStep<PptxEditChange>): PptxEditChange {
    return this.replay(step, 'redo');
  }

  private replay(step: EngineStep<PptxEditChange>, direction: 'undo' | 'redo'): PptxEditChange {
    const undo = step.undo as PptxUndo;
    this.parts.restore(undo.parts, direction);
    return this.changeOf(undo, direction);
  }

  model(): PptxEditModel {
    const fonts = new Set<string>();
    const master = this.masters()[0];
    const info = master ? this.master(master) : undefined;
    if (info) for (const face of [info.fonts.major, info.fonts.minor]) if (face) fonts.add(face);
    for (const slide of this.slides()) collectFonts(this.parts.text(slide.part) ?? '', fonts);
    return {
      ...this.size(),
      slides: this.slideList(),
      sections: this.sectionList(),
      layouts: this.layoutList(),
      themeColors: Object.fromEntries(
        info ? ['tx1', 'bg1', 'tx2', 'bg2', 'accent1', 'accent2', 'accent3', 'accent4', 'accent5', 'accent6', 'hlink', 'folHlink'].flatMap((name) => {
          const hex = schemeColor(name, { master: info.info, defaultStyle: '' });
          return hex ? [[name, hex]] : [];
        }) : [],
      ),
      fonts: [...fonts],
    };
  }

  private sectionList(): PptxSection[] {
    return sectionsOf(this.text(PRESENTATION), this.parts.tree(PRESENTATION), this.slides().map((s) => s.id));
  }

  private layoutList(): PptxEditModel['layouts'] {
    return this.layouts().map((l) => ({ id: l.part, name: l.name, type: l.type }));
  }

  async read(raw: Record<string, unknown>): Promise<unknown> {
    const o = new OpReader(raw);
    switch (o.choice('kind', ['slide', 'text', 'notes', 'comments', 'find', 'copy', 'link', 'source', 'sourceSlide', 'sourceClose', 'chart'])) {
      case 'slide':
        return this.slideView(o.string('slide'), new Set(o.has('known') ? o.strings('known') : []));
      case 'text': {
        const target = parseTarget(o);
        const { xml, body, shape } = this.textBody(target);
        return { paragraphs: textModel(xml, body, this.textContext(target, shape, xml, body)) };
      }
      case 'notes':
        return { text: this.notesPlain(o.string('slide')) };
      case 'comments': {
        const slide = this.slide(o.string('slide')).part;
        const found = this.commentParts(slide);
        return { list: found.flatMap((c) => c.found?.list ?? []), me: userName(), ...(found.some((c) => !c.found) ? { unknown: true } : {}) };
      }
      case 'find':
        return this.find(parseFindQuery(o.object('query')));
      case 'link':
        return this.linkAt(parseTarget(o), o.pos('from'), o.pos('to'));
      case 'chart':
        return this.chartView(o.string('slide'), o.string('shape', 16));
      case 'source':
        return this.openSource(o.string('id', 64), o.bytes('data'));
      case 'sourceClose':
        if (this.source?.id === o.string('id', 64)) this.source = undefined;
        return null;
      case 'sourceSlide': {
        const { parts } = this.sourceOf(o.string('source', 64));
        const slide = o.string('slide');
        if (!deckSlides(parts).some((s) => s.part === slide)) throw blocked(SLIDE_GONE);
        return (await renderPptx(await slidePackage(parts, slide))).getSlide(0);
      }
      case 'copy':
        return this.copyToClip(o.string('slide'), o.strings('shapes'), o.string('clip', 64));
    }
  }

  snapshot(): EngineSnapshot {
    const over = new Map(this.parts.over);
    const view = new DeckParts(this.parts.zip, this.parts.baseTexts);
    view.reset(over);
    return {
      build: async (o): Promise<EngineBuild> => buildDeck(this.base, view, o.onYield),
      verify: async (bytes, o): Promise<void> => verifyDeck(bytes, view, o),
    };
  }

  // ----- reading -----

  private text(part: string): string {
    const xml = this.parts.text(part);
    if (xml === undefined) throw new Error(`the part ${part} is missing`);
    return xml;
  }

  private slides(): DeckSlideRef[] {
    return deckSlides(this.parts);
  }

  private slide(id: string): DeckSlideRef {
    const slide = this.slides().find((s) => s.part === id);
    if (!slide) throw blocked(SLIDE_GONE);
    return slide;
  }

  private slideLock(part: string, parts = this.parts): string | undefined {
    const xml = parts.text(part);
    try {
      const root = xml === undefined ? undefined : parts.tree(part);
      if (root && isKnownPml(xml!, 'p:sld', root) && path(root, 'p:cSld', 'p:spTree')) return undefined;
    } catch {
      // damaged
    }
    return 'This slide is damaged or written in a way FileStudio cannot edit. It stays as it is.';
  }

  private slideList(): PptxEditSlide[] {
    return this.slides().map(({ part }) => {
      const xml = this.parts.text(part) ?? '';
      const notesPart = this.parts.relTarget(part, 'notesSlide');
      const notes = (notesPart && this.parts.text(notesPart)) || '';
      const comments = this.parts.rels(part).filter((r) => r.type === 'comments' && !r.external).map((r) => this.parts.text(r.target) ?? '').join('\0');
      let hit = this.outlineCache.get(part);
      if (!hit || hit.xml !== xml || hit.notes !== notes || hit.comments !== comments) {
        const locked = this.slideLock(part);
        const count = comments ? this.commentParts(part).reduce((n, c) => n + countComments(c.found?.list ?? []), 0) : 0;
        hit = { xml, notes, comments, info: { title: slideTitle(xml), hidden: isHiddenSlide(xml), hasNotes: notesText(notes).trim() !== '', ...(count ? { comments: count } : {}), ...(locked ? { locked } : {}) } };
        this.outlineCache.set(part, hit);
      }
      return { id: part, layout: this.parts.relTarget(part, 'slideLayout') ?? '', ...hit.info };
    });
  }

  private masters(parts = this.parts): string[] {
    const xml = parts.text(PRESENTATION)!;
    const rels = parts.rels(PRESENTATION);
    return (kid(parts.tree(PRESENTATION), 'p:sldMasterIdLst')?.kids ?? []).flatMap((k) => {
      const rel = rels.find((r) => r.id === attrsAt(xml, k)['r:id'] && !r.external);
      return rel && parts.has(rel.target) ? [parts.realName(rel.target)] : [];
    });
  }

  /** Layouts of every master in their order. */
  private layouts(parts = this.parts): Array<{ part: string; name: string; type: string; master: string }> {
    return this.masters(parts).flatMap((master) => {
      const xml = parts.text(master);
      if (!xml) return [];
      const rels = parts.rels(master);
      const list = /<p:sldLayoutIdLst\b[\s\S]*?<\/p:sldLayoutIdLst>/.exec(xml)?.[0] ?? '';
      return [...list.matchAll(/<p:sldLayoutId\s[^>]*>/g)].flatMap((m) => {
        const rel = rels.find((r) => r.id === attrsOf(m[0])['r:id'] && !r.external);
        const part = rel && parts.has(rel.target) ? parts.realName(rel.target) : undefined;
        const layout = part && parts.text(part);
        if (!part || !layout) return [];
        return [{ part, master, name: firstTagAttrs(layout, 'p:cSld').name ?? '', type: firstTagAttrs(layout, 'p:sldLayout').type ?? 'cust' }];
      });
    });
  }

  private master(part: string): { info: MasterInfo; fonts: { major: string; minor: string } } {
    const xml = this.parts.text(part) ?? '';
    const themePart = this.parts.relTarget(part, 'theme');
    const theme = (themePart && this.parts.text(themePart)) || '';
    const hit = this.masterCache.get(part);
    if (hit?.xml === xml) return hit;
    const txStyle = (name: string): string => new RegExp(`<p:${name}>([\\s\\S]*?)</p:${name}>`).exec(xml)?.[1] ?? '';
    const face = (name: string): string => attrsOf(new RegExp(`<a:${name}>[\\s\\S]*?(<a:latin\\b[^>]*>)`).exec(theme)?.[1] ?? '').typeface ?? '';
    const made = {
      xml,
      info: {
        theme: readTheme(theme),
        clrMap: firstTagAttrs(xml, 'p:clrMap'),
        placeholders: placeholderStyles(xml),
        titleStyle: txStyle('titleStyle'),
        bodyStyle: txStyle('bodyStyle'),
        otherStyle: txStyle('otherStyle'),
      },
      fonts: { major: face('majorFont'), minor: face('minorFont') },
    };
    this.masterCache.set(part, made);
    return made;
  }

  private textContext(target: PptxTextTarget, shape: ShapeEntry, xml: string, body: XNode, parts = this.parts): TextContext {
    const layoutPart = parts.relTarget(target.slide, 'slideLayout');
    const masterPart = (layoutPart && this.parts.relTarget(layoutPart, 'slideMaster')) || this.masters()[0];
    const master = masterPart ? this.master(masterPart) : { info: { theme: readTheme(''), clrMap: {}, placeholders: [], titleStyle: '', bodyStyle: '', otherStyle: '' }, fonts: { major: '', minor: '' } };
    const markup: PartMarkup = {
      master: master.info,
      layout: layoutPart ? placeholderStyles(this.parts.text(layoutPart) ?? '') : [],
      defaultStyle: /<p:defaultTextStyle>([\s\S]*?)<\/p:defaultTextStyle>/.exec(this.text(PRESENTATION))?.[1] ?? '',
    };
    const list = kid(body, 'a:lstStyle');
    const lstStyle = list ? xml.slice(list.openEnd, list.closeStart) : '';
    const chain = target.cell ? (lvl: number): string[] => [levelStyle(lstStyle, lvl), levelStyle(markup.defaultStyle, lvl)] : shapeChain(src(xml, shape.node), markup, lstStyle);
    const fontRef = target.cell ? undefined : path(shape.node, 'p:style', 'a:fontRef');
    return { markup, chain: (lvl) => chain(lvl).filter(Boolean), fonts: master.fonts, ...(fontRef ? { fontRef: src(xml, fontRef) } : {}) };
  }

  private shapes(slide: string): SlideShapes {
    return readShapes(this.text(slide), this.parts.tree(slide));
  }

  private shape(shapes: SlideShapes, id: string): ShapeEntry {
    const shape = shapes.byId.get(id);
    if (!shape) throw blocked(SHAPE_GONE);
    return shape;
  }

  /** Shapes for move / delete / copy: on the slide itself, not in a group. */
  private topShapes(shapes: SlideShapes, ids: readonly string[]): ShapeEntry[] {
    const picked = new Set(ids.map((id) => this.shape(shapes, id)));
    for (const shape of picked) if (shape.parent) throw blocked(IN_GROUP);
    return shapes.list.filter((s) => picked.has(s));
  }

  /** The text body of a target (checked: it exists and can be edited). */
  private textBody(target: PptxTextTarget): { shapes: SlideShapes; shape: ShapeEntry; xml: string; body: XNode } {
    this.slide(target.slide);
    const lock = this.slideLock(target.slide);
    if (lock) throw blocked(lock);
    const shapes = this.shapes(target.slide);
    const shape = this.shape(shapes, target.shape);
    const { xml } = shapes;
    let body: XNode | undefined;
    let missing: Splice | undefined;
    if (target.cell) {
      const cell = this.cell(xml, shape, target.cell);
      if (isSet(attrsAt(xml, cell).hMerge) || isSet(attrsAt(xml, cell).vMerge)) throw blocked('This cell is covered by a merged cell. Edit the merged cell instead.');
      body = kid(cell, 'a:txBody');
      if (!body) missing = insertInto(xml, cell, '<a:txBody><a:bodyPr/><a:lstStyle/><a:p/></a:txBody>', cell.kids[0]);
    } else if (shape.node.name === 'p:sp') {
      if (isSet(shapeLocks(xml, shape.node).noTextEdit)) throw blocked('The text of this object is locked in the presentation.');
      body = kid(shape.node, 'p:txBody');
      if (!body) missing = insertInto(xml, shape.node, EMPTY_SHAPE_TEXT, kid(shape.node, 'p:extLst'));
    }
    if (missing) {
      // An object without a text body: as if it had an empty one (written only with an edit).
      const withBody = splice(xml, [missing]);
      const now = readShapes(withBody, parseXmlTree(withBody));
      const same = this.shape(now, target.shape);
      const place = target.cell ? kid(this.cell(withBody, same, target.cell), 'a:txBody') : kid(same.node, 'p:txBody');
      return { shapes: now, shape: same, xml: withBody, body: place! };
    }
    if (!body || !kid(body, 'a:p')) throw blocked('This object has no text that can be edited here.');
    return { shapes, shape, xml, body };
  }

  private cell(xml: string, shape: ShapeEntry, [r, c]: [number, number]): XNode {
    const table = tableOf(shape.node);
    const row = table?.kids.filter((k) => k.name === 'a:tr')[r];
    const cell = row?.kids.filter((k) => k.name === 'a:tc')[c];
    if (!cell) throw blocked('This table cell does not exist any more. Nothing was changed.');
    return cell;
  }

  // ----- the slide as it looks now -----

  private async slideView(id: string, known: ReadonlySet<string>): Promise<PptxEditSlideView> {
    this.slide(id);
    const index = this.slides().findIndex((s) => s.part === id);
    const slide = (await renderPptx(await slidePackage(this.parts, id))).getSlide(0);
    const strip = (elements: readonly unknown[]): void => {
      for (const el of elements as Array<{ type?: string; ref?: string; base64?: string; pictureKnown?: boolean; elements?: unknown[] }>) {
        if (el.type === 'image' && el.ref && known.has(el.ref)) {
          el.base64 = '';
          el.pictureKnown = true;
        }
        if (Array.isArray(el.elements)) strip(el.elements);
      }
    };
    if (known.size > 0) strip(slide.elements);
    return { id, slide: { ...slide, index }, shapes: this.slideLock(id) ? [] : this.shapeInfos(id) };
  }

  private shapeInfos(slide: string): PptxShapeInfo[] {
    const shapes = this.shapes(slide);
    const { xml } = shapes;
    const video = 'Video and sound are not edited here.';
    let rels: Relationship[] | undefined;
    return shapes.list.map((s): PptxShapeInfo => {
      const { node } = s;
      const c = attrsAt(xml, s.cNvPr);
      const info: PptxShapeInfo = {
        id: s.id,
        ...(s.parent ? { parent: s.parent.id } : {}),
        kind: 'object',
        name: c.name ?? '',
        alt: c.descr ?? '',
        text: false,
        arrange: !s.parent,
        style: false,
      };
      const locks = shapeLocks(xml, node);
      const ph = placeholderOf(node);
      if (ph) info.placeholder = attrsAt(xml, ph).type ?? 'obj';
      const table = tableOf(node);
      const uri = attrsAt(xml, path(node, 'a:graphic', 'a:graphicData')).uri ?? '';
      if (node.name === 'mc:AlternateContent') {
        info.locked = 'FileStudio keeps this object as it is (an equation, ink, 3D model or newer chart). It can be deleted or put to the front or back.';
      } else if (node.name === 'p:grpSp') info.kind = 'group';
      else if (node.name === 'p:cxnSp') info.kind = 'line';
      else if (node.name === 'p:pic') {
        info.kind = 'picture';
        if (isMedia(node)) info.locked = video;
      } else if (table) {
        info.kind = 'table';
        info.rows = table.kids.filter((k) => k.name === 'a:tr').length;
        info.columns = kid(table, 'a:tblGrid')?.kids.filter((k) => k.name === 'a:gridCol').length ?? 0;
        info.text = true;
      } else if (node.name === 'p:sp') {
        info.kind = 'shape';
        info.text = (!kid(node, 'p:txBody') || path(node, 'p:txBody', 'a:p') !== undefined) && !isSet(locks.noTextEdit);
      } else if (/\/chart(?:ex)?$/.test(uri)) info.kind = 'chart';
      const spPr = kid(node, 'p:spPr');
      if (spPr && (node.name === 'p:sp' || node.name === 'p:cxnSp' || node.name === 'p:pic')) {
        info.style = !isMedia(node);
        const color = (owner: XNode | undefined): PptxColor | undefined => (kid(owner, 'a:noFill') ? 'none' : plainColor(src(xml, kid(owner, 'a:solidFill'))));
        const ln = kid(spPr, 'a:ln');
        const width = Number(attrsAt(xml, ln).w);
        Object.assign(info, defined({ fill: color(spPr), line: color(ln), lineWidth: width > 0 ? width / EMU_PER_PT : undefined }), info.style ? readLook(xml, node) : {});
      }
      if (canLink(s)) {
        info.canLink = true;
        const click = kid(s.cNvPr, 'a:hlinkClick');
        if (click) info.link = readLink(src(xml, click), (rels ??= this.parts.rels(slide)));
      }
      const sites = connectionSites(xml, node);
      if (sites && !info.locked) info.sites = sites;
      if (node.name === 'p:cxnSp') {
        const props = path(node, 'p:nvCxnSpPr', 'p:cNvCxnSpPr');
        Object.assign(info, defined({ start: attrsAt(xml, kid(props, 'a:stCxn')).id, end: attrsAt(xml, kid(props, 'a:endCxn')).id }));
      }
      const crop = node.name === 'p:pic' ? cropOf(xml, node) : undefined;
      if (crop) info.crop = crop;
      const spaces = spacesOf(xml, s);
      const own = this.boxOf(slide, xml, node);
      const box = own && spaces?.reduce((b, g) => outOfGroup(g, b), own);
      if (box) {
        if (s.parent && node.name !== 'mc:AlternateContent') info.move = true;
        const pt = (v: number): number => Math.round((v / EMU_PER_PT) * 1000) / 1000;
        Object.assign(info, { x: pt(box.x), y: pt(box.y), w: pt(box.w), h: pt(box.h), rot: box.rot / 60000, flipH: box.flipH, flipV: box.flipV });
      }
      return info;
    });
  }

  /** The box of a shape: its own, else the one of its placeholder in the layout or master. */
  private boxOf(slide: string, xml: string, node: XNode, parts = this.parts): Box | undefined {
    const own = readBox(xml, xfrmOf(node));
    if (own) return own;
    for (const base of this.placeholderBases(slide, xml, node, parts)) {
      const box = readBox(base.xml, xfrmOf(base.node));
      if (box) return box;
    }
    return undefined;
  }

  /** The placeholders of the layout and of the master a placeholder takes its look from. */
  private placeholderBases(slide: string, xml: string, node: XNode, parts = this.parts): Array<{ node: XNode; xml: string }> {
    const ph = placeholderOf(node);
    const layout = ph && parts.relTarget(slide, 'slideLayout');
    if (!layout) return [];
    const { type, idx } = attrsAt(xml, ph);
    const find = (part: string, t: string | undefined, i: string | undefined): { node: XNode; xml: string; type?: string } | undefined => {
      let tree: XNode;
      try {
        tree = this.parts.tree(part);
      } catch {
        return undefined;
      }
      const text = this.text(part);
      const list = (path(tree, 'p:cSld', 'p:spTree')?.kids ?? []).flatMap((n) => {
        const p = placeholderOf(n);
        return p ? [{ n, a: attrsAt(text, p) }] : [];
      });
      const hit = (i !== undefined ? list.find((x) => x.a.idx === i) : undefined) ?? (t !== undefined || i === undefined ? list.find((x) => (x.a.type ?? 'obj') === (t ?? 'obj')) : undefined);
      return hit && { node: hit.n, xml: text, type: hit.a.type };
    };
    const inLayout = find(layout, type, idx);
    const master = this.parts.relTarget(layout, 'slideMaster');
    const t = type ?? inLayout?.type ?? 'obj';
    const inMaster = master ? find(master, MASTER_TYPE[t] ?? t, undefined) : undefined;
    return [inLayout, inMaster].flatMap((base) => base ?? []);
  }

  // ----- changing -----

  /** The slide ready for a change: ids written, prefixes declared (both only where the file lacks them). */
  private edit(slide: string): SlideShapes {
    this.slide(slide);
    const lock = this.slideLock(slide);
    if (lock) throw blocked(lock);
    this.declarePrefixes(slide);
    const shapes = this.shapes(slide);
    if (shapes.idFixes.length === 0) return shapes;
    this.parts.set(slide, splice(shapes.xml, shapes.idFixes));
    return this.shapes(slide);
  }

  /** Every slide this edit changed gets its computed ids, also when it did not go through edit() (a copy, Replace All, a link). */
  private writeIds(before: ReadonlyMap<string, { data: PartData | null }>): void {
    for (const { part } of this.slides()) {
      const key = part.toLowerCase();
      if (this.parts.over.get(key)?.data === before.get(key)?.data || this.slideLock(part)) continue;
      const { xml, idFixes } = this.shapes(part);
      if (idFixes.length > 0) this.parts.set(part, splice(xml, idFixes));
    }
  }

  private declarePrefixes(part: string): void {
    const xml = this.text(part);
    const root = this.parts.tree(part);
    const tag = xml.slice(root.start, root.openEnd);
    const have = attrsOf(tag);
    const missing = Object.entries(PML_NAMESPACES).filter(([prefix]) => have[`xmlns:${prefix}`] === undefined);
    if (missing.length > 0) this.parts.set(part, splice(xml, [{ start: root.start, end: root.openEnd, text: withAttrs(tag, Object.fromEntries(missing.map(([p, uri]) => [`xmlns:${p}`, uri]))) }]));
  }

  private async run(op: PptxEditOp): Promise<{ label: string; select?: NewSelection }> {
    switch (op.kind) {
      case 'text':
        if ('at' in op) {
          this.editText(op, (xml, body) => {
            const nodes = body.kids.filter((k) => k.name === 'a:p');
            const end: PptxTextPos = [nodes.length - 1, readPara(xml, nodes[nodes.length - 1]).text.length];
            return replaceInBody(xml, body, op.at === 'all' ? [0, 0] : end, end, op.text);
          });
          return { label: 'Edit Text', select: { slide: op.slide, shapes: [op.shape] } };
        }
        // From the last range to the first one, so that the places before stay right.
        for (const [i, [from, to]] of [...this.placesNow(op, op.from, op.to).entries()].reverse()) {
          if (i === 0 && !op.text && op.was !== undefined && from[0] === to[0] && from[1] === to[1]) continue; // it is gone already
          this.editText(op, (xml, body) => replaceInBody(xml, body, from, to, i === 0 ? op.text : '', op.style));
        }
        return { label: 'Edit Text', select: { slide: op.slide, shapes: [op.shape] } };
      case 'format': {
        const places = op.from && op.to && this.placesNow(op, op.from, op.to, true);
        const [from, to] = places ? [places[0][0], places[places.length - 1][1]] : [op.from, op.to];
        this.editText(op, (xml, body) => {
          const nodes = body.kids.filter((k) => k.name === 'a:p');
          const last = nodes.length - 1;
          return formatInBody(xml, body, from ?? [0, 0], to ?? [last, readPara(xml, nodes[last]).text.length], op.style, op.clear === true);
        });
        return { label: 'Format Text', select: { slide: op.slide, shapes: [op.shape] } };
      }
      case 'paragraph': {
        let { from, to } = op;
        if (op.was !== undefined && from !== undefined) {
          const line = op.was.split('\n')[to ?? from] ?? '';
          const places = this.placesNow(op, [from, 0], [to ?? from, line.length], true);
          [from, to] = [places[0][0][0], places[places.length - 1][1][0]];
        }
        this.editText(op, (xml, body, ctx) => styleParagraphs(xml, body, from ?? 0, to ?? from ?? body.kids.filter((k) => k.name === 'a:p').length - 1, op.style, ctx().chain));
        return { label: 'Format Paragraph', select: { slide: op.slide, shapes: [op.shape] } };
      }
      case 'link':
        this.setLink(op);
        return { label: op.link ? 'Link' : 'Remove Link', select: { slide: op.slide, shapes: [op.shape] } };
      case 'notes':
        this.setNotes(op.slide, op.was === undefined ? op.text : mergeText(op.was, this.notesPlain(op.slide), op.text));
        return { label: 'Edit Notes' };
      case 'commentAdd':
        this.addComment(op.slide, op.author, op.text);
        return { label: 'Add Comment' };
      case 'commentReply':
        this.addComment(op.slide, op.author, op.text, op.comment);
        return { label: 'Answer Comment' };
      case 'commentEdit':
        this.editComment(op.slide, op.comment, op.text);
        return { label: 'Change Comment' };
      case 'commentDelete':
        this.deleteComment(op.slide, op.comment);
        return { label: 'Delete Comment' };
      case 'slideAdd':
        return { label: 'Add Slide', select: { slide: this.addSlide(op.after, op.layout), shapes: [] } };
      case 'slideDuplicate':
        return { label: 'Duplicate Slide', select: { slide: await this.duplicateSlides(op.slides), shapes: [] } };
      case 'slideImport':
        return { label: 'Insert Slides', select: { slide: await this.importSlides(op), shapes: [] } };
      case 'slideDelete':
        this.deleteSlides(op.slides);
        return { label: 'Delete Slide' };
      case 'slideMove':
        this.moveSlides(op.slides, op.before, op.section);
        return { label: 'Move Slide' };
      case 'sectionAdd':
        this.addSection(op.from, op.name);
        return { label: 'Add Section' };
      case 'sectionRename': {
        const { node } = this.section(op.section);
        const xml = this.text(PRESENTATION);
        if (attrsAt(xml, node).name !== op.name) this.parts.set(PRESENTATION, splice(xml, [{ start: node.start, end: node.openEnd, text: withAttrs(xml.slice(node.start, node.openEnd), { name: op.name }) }]));
        return { label: 'Rename Section' };
      }
      case 'sectionMove':
        this.moveSection(op.section, op.before);
        return { label: 'Move Section' };
      case 'sectionDelete':
        this.deleteSection(op.section, op.slides);
        return { label: op.section === null ? 'Remove All Sections' : op.slides ? 'Delete Section and Slides' : 'Remove Section' };
      case 'slideHide':
        for (const slide of op.slides) {
          this.edit(slide);
          const xml = this.text(slide);
          const root = this.parts.tree(slide);
          if (isHiddenSlide(xml) !== op.hidden) this.parts.set(slide, splice(xml, [{ start: root.start, end: root.openEnd, text: withAttrs(xml.slice(root.start, root.openEnd), { show: op.hidden ? 0 : null }) }]));
        }
        return { label: op.hidden ? 'Hide Slide' : 'Show Slide' };
      case 'slideSize':
        this.resizeSlides(op);
        return { label: 'Slide Size' };
      case 'slideBackground':
        for (const slide of op.slides) this.setBackground(slide, op.color);
        return { label: 'Slide Background' };
      case 'geometry':
        this.setGeometry(op);
        return { label: 'Move Object', select: { slide: op.slide, shapes: op.items.map((i) => i.shape) } };
      case 'shapeDelete':
        this.deleteShapes(op.slide, op.shapes);
        return { label: 'Delete Object' };
      case 'shapeDuplicate':
        return { label: 'Duplicate Object', select: { slide: op.slide, shapes: await this.duplicateShapes(op) } };
      case 'shapeOrder':
        this.orderShapes(op);
        return { label: 'Change Order', select: { slide: op.slide, shapes: op.shapes } };
      case 'shapeInsert': {
        const { xml, spTree, maxId } = this.edit(op.slide);
        this.parts.set(op.slide, splice(xml, [insertInto(xml, spTree, newShapeXml(op, maxId + 1), kid(spTree, 'p:extLst'))]));
        const { start, end } = op;
        if ((start || end) && !NEW_LINES[op.type]) throw invalid('start');
        if (start || end) this.followLines(op.slide, undefined, new Map([[String(maxId + 1), { start, end }]]));
        return { label: 'Insert Object', select: { slide: op.slide, shapes: [String(maxId + 1)] } };
      }
      case 'pictureInsert':
        return { label: 'Insert Picture', select: { slide: op.slide, shapes: [this.insertPicture(op)] } };
      case 'pictureReplace':
        this.replacePicture(op.slide, op.shape, op.data);
        return { label: 'Replace Picture', select: { slide: op.slide, shapes: [op.shape] } };
      case 'altText': {
        const { xml, byId } = this.edit(op.slide);
        const { cNvPr } = byId.get(op.shape) ?? this.shape(this.shapes(op.slide), op.shape);
        if (!cNvPr) throw blocked('This object cannot have an alternative text.');
        const text = withAttrs(xml.slice(cNvPr.start, cNvPr.openEnd), { descr: op.text || null });
        this.parts.set(op.slide, splice(xml, [{ start: cNvPr.start, end: cNvPr.openEnd, text }]));
        return { label: 'Alternative Text', select: { slide: op.slide, shapes: [op.shape] } };
      }
      case 'shapeStyle':
        this.styleShapes(op);
        return { label: 'Format Object', select: { slide: op.slide, shapes: op.shapes } };
      case 'tableCreate':
        return { label: 'Insert Table', select: { slide: op.slide, shapes: [this.createTable(op)] } };
      case 'tableInsert':
      case 'tableDelete':
        this.editTable(op);
        return { label: op.kind === 'tableInsert' ? `Insert Table ${op.what === 'row' ? 'Row' : 'Column'}` : `Delete Table ${op.what === 'row' ? 'Rows' : 'Columns'}`, select: { slide: op.slide, shapes: [op.shape] } };
      case 'tableMerge':
        this.mergeCells(op);
        return { label: 'Merge Cells', select: { slide: op.slide, shapes: [op.shape] } };
      case 'tableSplit':
        this.splitCell(op);
        return { label: 'Split Cell', select: { slide: op.slide, shapes: [op.shape] } };
      case 'cellStyle':
        this.styleCells(op);
        return { label: 'Format Cells', select: { slide: op.slide, shapes: [op.shape] } };
      case 'textAnchor':
        this.anchorText(op);
        return { label: 'Text Position', select: { slide: op.slide, shapes: op.shapes } };
      case 'shapePaste': {
        const { clip } = this;
        if (clip?.id !== op.clip) throw blocked(CLIP_GONE);
        this.edit(op.slide);
        return { label: 'Paste Object', select: { slide: op.slide, shapes: await this.copyShapes(clip.parts, clip.slide, clip.shapes, op, clip.shared) } };
      }
      case 'shapeGroup':
        return { label: 'Group Objects', select: { slide: op.slide, shapes: [this.groupShapes(op.slide, op.shapes)] } };
      case 'shapeUngroup':
        return { label: 'Ungroup Objects', select: { slide: op.slide, shapes: this.ungroupShapes(op.slide, op.shapes) } };
      case 'pictureCrop':
        this.cropPicture(op);
        return { label: 'Crop Picture', select: { slide: op.slide, shapes: [op.shape] } };
      case 'chartEdit':
        await this.editChart(op);
        return { label: 'Edit Chart', select: { slide: op.slide, shapes: [op.shape] } };
      case 'replaceAll':
        this.replaceAll(op.query, op.text);
        return { label: 'Replace All' };
    }
  }

  /** The range from..to of an op in the text of now (PptxBasedOn). `whole`: refused when nothing of the range is left. */
  private placesNow(op: PptxTextTarget & PptxBasedOn, from: PptxTextPos, to: PptxTextPos, whole = false): Array<[PptxTextPos, PptxTextPos]> {
    if (op.was === undefined) return [[from, to]];
    const { xml, body } = this.textBody(op);
    const now = body.kids.filter((k) => k.name === 'a:p').map((k) => readPara(xml, k).text).join('\n');
    if (op.was === now) return [[from, to]];
    const { was } = op;
    const word = /[\p{L}\p{N}]/u;
    // Rows and columns can have moved: a cell with nothing of the old text is another cell.
    if (op.cell && (word.test(was) ? !keptPieces(was, now).some(([a, , length]) => word.test(was.slice(a, a + length))) : word.test(now))) throw new EngineRefusal('invalid', TEXT_CHANGED);
    const [a, b] = [indexOfPos(was, from), indexOfPos(was, to)];
    if (b < a) throw new EngineRefusal('invalid', 'The range is not valid.');
    const ranges = rangesNow(was, now, a, b);
    if (whole && a < b && ranges[0][0] === ranges[0][1]) throw new EngineRefusal('invalid', TEXT_CHANGED);
    return ranges.map(([x, y]) => [posOfIndex(now, x), posOfIndex(now, y)]);
  }

  private editText(target: PptxTextTarget, make: (xml: string, body: XNode, ctx: () => TextContext) => Splice[]): void {
    this.edit(target.slide);
    const { xml, body, shape } = this.textBody(target);
    if (xml !== this.text(target.slide)) this.parts.set(target.slide, xml); // the missing text body
    const count = body.kids.filter((k) => k.name === 'a:p').length;
    const edits = make(xml, body, () => this.textContext(target, shape, xml, body));
    this.parts.set(target.slide, splice(xml, edits));
    if (!target.cell) this.moveParagraphAnimations(target, count, edits);
    this.pruneRels(target.slide, xml);
  }

  /** Effects of single paragraphs (p:pRg) follow their paragraph when the number of paragraphs changes. */
  private moveParagraphAnimations(target: PptxTextTarget, oldCount: number, edits: readonly Splice[]): void {
    const now = this.textBody(target);
    const added = now.body.kids.filter((k) => k.name === 'a:p').length - oldCount;
    if (added === 0 || !now.xml.includes('<p:pRg')) return;
    // One replaced range: the paragraphs from its start; the ones it removed lose their effects.
    const old = edits[0];
    const first = now.body.kids.filter((k) => k.name === 'a:p' && k.start < old.start).length;
    const lastRemoved = added < 0 ? first - added : first;
    const { root, xml } = now.shapes;
    const isTarget = (n: XNode): XNode | undefined => (attrsAt(xml, n).spid === target.shape ? path(n, 'p:txEl', 'p:pRg') : undefined);
    const range = (n: XNode): [number, number] => [Number(attrsAt(xml, n).st), Number(attrsAt(xml, n).end)];
    const shifts: Splice[] = [];
    for (const n of walkNodes(root)) {
      const pRg = n.name === 'p:spTgt' ? isTarget(n) : undefined;
      if (!pRg) continue;
      const map = (p: number): number => (p <= first ? p : added < 0 && p <= lastRemoved ? first : p + added);
      const [st, end] = range(pRg);
      shifts.push({ start: pRg.start, end: pRg.openEnd, text: withAttrs(xml.slice(pRg.start, pRg.openEnd), { st: map(st), end: map(end) }) });
    }
    const removed = removeAnimations(
      xml,
      root,
      (n) => {
        const pRg = isTarget(n);
        if (!pRg || added > 0) return false;
        const [st, end] = range(pRg);
        return st > first && end <= lastRemoved;
      },
      (spid) => spid === target.shape,
    );
    const kept = shifts.filter((s) => !removed.some((r) => s.start >= r.start && s.end <= r.end));
    this.parts.set(target.slide, splice(xml, [...kept, ...removed]));
  }

  /** The link at a place (then from..to is the whole link) or in a range of a text. */
  private linkAt(target: PptxTextTarget, from: PptxTextPos, to: PptxTextPos): { link: PptxLinkInfo | null; from: PptxTextPos; to: PptxTextPos } {
    const { xml, body } = this.textBody(target);
    const nodes = body.kids.filter((k) => k.name === 'a:p');
    const rels = this.parts.rels(target.slide);
    const paras = new Map<number, TextPara>();
    const para = (i: number): TextPara => paras.get(i) ?? paras.set(i, readPara(xml, nodes[i])).get(i)!;
    for (const pos of [from, to]) checkPos(nodes, (i) => para(i).text, pos);
    const clickOf = (piece: TextPiece): string => /<a:hlinkClick\b[^>]*>/.exec(piece.rPr)?.[0] ?? '';
    const key = (piece: TextPiece): string => JSON.stringify(clickOf(piece) && readLink(clickOf(piece), rels));
    const isCaret = from[0] === to[0] && from[1] === to[1];
    for (let i = from[0]; i <= to[0]; i++) {
      const { pieces, text } = para(i);
      const [a, b] = [i === from[0] ? from[1] : 0, i === to[0] ? to[1] : text.length];
      let pos = 0;
      for (const [n, piece] of pieces.entries()) {
        const end = pos + piece.text.length;
        if (clickOf(piece) && (isCaret ? pos <= a && a <= end : pos < b && end > a)) {
          const link = readLink(clickOf(piece), rels);
          if (!isCaret) return { link, from, to };
          let [first, last] = [n, n];
          while (first > 0 && key(pieces[first - 1]) === key(piece)) first--;
          while (last < pieces.length - 1 && key(pieces[last + 1]) === key(piece)) last++;
          const start = paraText(pieces.slice(0, first)).length;
          return { link, from: [i, start], to: [i, start + paraText(pieces.slice(first, last + 1)).length] };
        }
        pos = end;
      }
    }
    return { link: null, from, to };
  }

  private setLink(op: Extract<PptxEditOp, { kind: 'link' }>): void {
    if (op.link && 'slide' in op.link) this.slide(op.link.slide);
    this.edit(op.slide);
    /** The new element; its relationship is made with it. */
    const make = (): string => {
      const { link } = op;
      if (!link) return '';
      if ('jump' in link) return `<a:hlinkClick r:id="" action="ppaction://hlinkshowjump?jump=${JUMPS[link.jump]}"/>`;
      if ('url' in link) return `<a:hlinkClick r:id="${this.parts.addRel(op.slide, 'hyperlink', link.url, true)}"/>`;
      const { part } = this.slide(link.slide);
      const there = this.parts.rels(op.slide).find((r) => !r.external && r.type === 'slide' && r.target.toLowerCase() === part.toLowerCase());
      return `<a:hlinkClick r:id="${there?.id ?? this.parts.addRel(op.slide, 'slide', part)}" action="ppaction://hlinksldjump"/>`;
    };
    if (!op.from || !op.to) {
      const shapes = this.shapes(op.slide);
      const { xml } = shapes;
      const shape = this.shape(shapes, op.shape);
      if (!canLink(shape)) throw blocked('This object cannot have a link here.');
      const cNvPr = shape.cNvPr!;
      const old = cNvPr.kids.filter((k) => k.name === 'a:hlinkClick' || (!op.link && k.name === 'a:hlinkHover'));
      if (!op.link && old.length === 0) return;
      const edits: Splice[] = old.map((k) => ({ start: k.start, end: k.end, text: '' }));
      const text = make();
      if (!text) this.parts.set(op.slide, splice(xml, edits));
      else {
        const without = splice(xml, edits);
        const now = this.shape(readShapes(without, parseXmlTree(without)), op.shape).cNvPr!;
        this.parts.set(op.slide, splice(without, [insertInto(without, now, text, now.kids[0])]));
      }
      this.pruneRels(op.slide, xml);
      return;
    }
    const places = this.placesNow(op, op.from, op.to, op.text === undefined);
    const from = places[0][0];
    let to = places[places.length - 1][1];
    if (op.text !== undefined) {
      const { text } = op;
      this.editText(op, (xml, body) => replaceInBody(xml, body, from, to, text));
      to = [from[0], from[1] + text.length];
    } else if (from[0] === to[0] && from[1] === to[1]) throw blocked('Select the text for the link first.');
    const click = make();
    this.editText(op, (xml, body) => changeRuns(xml, body, from, to, (rPr, name) => {
      if (name !== 'a:rPr') return rPr;
      const el = new XEl(rPr).remove('a:hlinkClick');
      return (click ? el.add(click, RPR_ORDER) : el.remove('a:hlinkMouseOver')).toString();
    }));
  }

  /** Removes the relationships of `part` that `before` used and nothing uses any more, and the parts only they led to. */
  private pruneRels(part: string, before: string): void {
    const now = this.text(part);
    const ids = (xml: string): Set<string> => new Set([...xml.matchAll(/\s(?:r|\w+):(?:id|embed|link|pict|dm|lo|qs|cs)\s*=\s*["']([^"']+)["']/g)].map((m) => m[1]));
    const used = ids(now);
    const gone = new Set([...ids(before)].filter((id) => !used.has(id)));
    if (gone.size === 0) return;
    const rels = this.parts.rels(part).filter((r) => gone.has(r.id));
    // A SmartArt drawing has no r:id in the slide: it goes with the data part.
    const all = this.parts.rels(part);
    if (rels.some((r) => r.type === 'diagramData') && !all.some((r) => r.type === 'diagramData' && !gone.has(r.id))) rels.push(...all.filter((r) => r.type === 'diagramDrawing'));
    const candidates = new Set<string>();
    for (const rel of rels) if (!rel.external && this.parts.has(rel.target)) for (const name of this.parts.reachable(rel.target)) candidates.add(name);
    this.parts.removeRels(part, new Set(rels.map((r) => r.id)));
    this.parts.dropUnreachable(candidates);
  }

  // ----- notes -----

  private notesBody(part: string, parts = this.parts): { xml: string; body: XNode } | undefined {
    const xml = parts.text(part)!;
    const tree = path(parts.tree(part), 'p:cSld', 'p:spTree');
    for (const node of tree?.kids ?? []) {
      const ph = node.name === 'p:sp' ? placeholderOf(node) : undefined;
      const body = kid(node, 'p:txBody');
      if (ph && attrsAt(xml, ph).type === 'body' && kid(body, 'a:p')) return { xml, body: body! };
    }
    return undefined;
  }

  private notesPlain(slide: string, parts = this.parts): string {
    if (parts === this.parts) this.slide(slide);
    const part = parts.relTarget(slide, 'notesSlide');
    if (!part || !this.notesEditable(part, parts)) return part ? notesText(parts.text(part) ?? '') : '';
    const found = this.notesBody(part, parts);
    return found ? found.body.kids.filter((k) => k.name === 'a:p').map((k) => readPara(found.xml, k).text).join('\n') : '';
  }

  private notesEditable(part: string, parts = this.parts): boolean {
    try {
      return isKnownPml(parts.text(part)!, 'p:notes', parts.tree(part));
    } catch {
      return false;
    }
  }

  private setNotes(slide: string, text: string): void {
    this.slide(slide);
    let part = this.parts.relTarget(slide, 'notesSlide');
    if (part && !this.notesEditable(part)) throw blocked('The notes of this slide are damaged or written in a way FileStudio cannot edit.');
    const old = this.notesPlain(slide);
    if (old === text) return;
    if (!part) {
      part = this.addNotesPart(slide);
    } else {
      this.declarePrefixes(part);
      if (!this.notesBody(part)) {
        const { xml, spTree, maxId } = readShapes(this.text(part), this.parts.tree(part));
        this.parts.set(part, splice(xml, [insertInto(xml, spTree, notesBodyShape(maxId + 1), kid(spTree, 'p:extLst'))]));
      }
    }
    // Only the changed piece: the format of the other paragraphs stays.
    const max = Math.min(old.length, text.length);
    let head = 0;
    while (head < max && old[head] === text[head]) head++;
    let tail = 0;
    while (tail < max - head && old[old.length - 1 - tail] === text[text.length - 1 - tail]) tail++;
    if (head > 0 && /[\uDC00-\uDFFF]/.test((old[head] ?? '') + (text[head] ?? ''))) head--;
    if (tail > 0 && /[\uDC00-\uDFFF]/.test(old[old.length - tail])) tail--;
    const at = (index: number): PptxTextPos => {
      const lines = old.slice(0, index).split('\n');
      return [lines.length - 1, lines[lines.length - 1].length];
    };
    const inserted = text.slice(head, text.length - tail);
    if (inserted.includes(OBJECT_CHAR)) throw blocked(LOCKED_PIECE);
    const { xml, body } = this.notesBody(part)!;
    this.parts.set(part, splice(xml, replaceInBody(xml, body, at(head), at(old.length - tail), inserted)));
    this.pruneRels(part, xml);
  }

  private addNotesPart(slide: string): string {
    const master = this.parts.relTarget(PRESENTATION, 'notesMaster') ?? this.addNotesMaster();
    const part = this.parts.freshName('ppt/notesSlides/notesSlide1.xml');
    this.parts.add(
      part,
      `${XML_HEAD}<p:notes ${PML_ROOT_ATTRS}><p:cSld><p:spTree>${GROUP_HEAD}` +
        '<p:sp><p:nvSpPr><p:cNvPr id="2" name="Slide Image Placeholder 1"/><p:cNvSpPr><a:spLocks noGrp="1" noRot="1" noChangeAspect="1"/></p:cNvSpPr><p:nvPr><p:ph type="sldImg"/></p:nvPr></p:nvSpPr><p:spPr/></p:sp>' +
        `${notesBodyShape(3)}</p:spTree></p:cSld><p:clrMapOvr><a:masterClrMapping/></p:clrMapOvr></p:notes>`,
      `${PML_TYPE}notesSlide+xml`,
    );
    this.parts.addRel(part, 'notesMaster', master);
    this.parts.addRel(part, 'slide', slide);
    this.parts.addRel(slide, 'notesSlide', part);
    return part;
  }

  /** A deck without notes has no notes master: PowerPoint's default one (slide picture and text), with a copy of the deck's theme. */
  private addNotesMaster(): string {
    const master = this.masters()[0];
    const themePart = master && this.parts.relTarget(master, 'theme');
    const theme = themePart && this.parts.text(themePart);
    if (!themePart || !theme || this.parts.rels(themePart).length > 0) {
      throw blocked('This presentation has no notes page yet, and FileStudio cannot add one to it. Add a note in PowerPoint first.');
    }
    const themeCopy = this.parts.freshName(themePart);
    this.parts.add(themeCopy, theme, 'application/vnd.openxmlformats-officedocument.theme+xml');
    const part = this.parts.freshName('ppt/notesMasters/notesMaster1.xml');
    this.parts.add(part, notesMasterXml(), `${PML_TYPE}notesMaster+xml`);
    this.parts.addRel(part, 'theme', themeCopy);
    const rid = this.parts.addRel(PRESENTATION, 'notesMaster', part);
    this.declarePrefixes(PRESENTATION);
    const xml = this.text(PRESENTATION);
    const root = this.parts.tree(PRESENTATION);
    const after = kid(root, 'p:sldMasterIdLst');
    const next = after ? root.kids[root.kids.indexOf(after) + 1] : root.kids[0];
    this.parts.set(PRESENTATION, splice(xml, [insertInto(xml, root, `<p:notesMasterIdLst><p:notesMasterId r:id="${rid}"/></p:notesMasterIdLst>`, next)]));
    return part;
  }

  // ----- comments -----

  /** The comment parts of a slide. `found` is missing for a form FileStudio does not know. */
  private commentParts(slide: string): Array<{ part: string; rel: string; xml: string; found?: FoundComments }> {
    const rels = this.parts.rels(slide).filter((r) => r.type === 'comments' && !r.external && this.parts.has(r.target));
    if (rels.length === 0) return [];
    const authors = readAuthors(this.parts.rels(PRESENTATION).filter((r) => AUTHOR_RELS.includes(r.type) && !r.external).map((r) => this.parts.text(r.target) ?? ''));
    return rels.map((rel) => {
      const xml = this.parts.text(rel.target) ?? '';
      const found = readComments(xml, authors);
      return { part: this.parts.realName(rel.target), rel: rel.id, xml, ...(found ? { found } : {}) };
    });
  }

  private comment(slide: string, id: string): { part: string; rel: string; xml: string; found: FoundComments; entry: CommentEntry } {
    this.slide(slide);
    for (const c of this.commentParts(slide)) {
      const entry = c.found?.entries.get(id);
      if (entry) return { ...c, found: c.found!, entry };
    }
    throw blocked('This comment is not on the slide any more. Nothing was changed.');
  }

  /** In the form the slide has already, else the one of the presentation, else the old one. */
  private addComment(slide: string, name: string, text: string, answerTo?: string): void {
    const { id: slideId } = this.slide(slide);
    const to = answerTo === undefined ? undefined : this.comment(slide, answerTo);
    const mine = this.commentParts(slide);
    if (!to && mine.some((c) => !c.found)) throw blocked(UNKNOWN_COMMENTS);
    const target = to ?? mine[0];
    const modern = target ? target.found!.modern : this.modernComments();
    const author = this.commentAuthor(name, modern);
    if (modern) {
      const body = `<p188:txBody xmlns:a="${PML_NAMESPACES.a}"><a:bodyPr/><a:lstStyle/>${modernParagraphs(text)}</p188:txBody>`;
      const head = `id="${newGuid()}" authorId="${escAttr(author.id)}" created="${new Date().toISOString().slice(0, -1)}"`;
      if (to) {
        const { thread } = to.entry;
        const list = thread.kids.find((k) => k.name.endsWith(':replyLst'));
        const reply = `<p188:reply ${head}>${body}</p188:reply>`;
        const before = thread.kids.find((k) => /:(?:txBody|extLst)$/.test(k.name));
        this.parts.set(to.part, splice(to.xml, [list ? insertInto(to.xml, list, reply) : insertInto(to.xml, thread, `<p188:replyLst>${reply}</p188:replyLst>`, before)]));
        return;
      }
      const part = target?.part ?? this.addModernPart(slide);
      const creation = [...walkNodes(this.parts.tree(slide))].map((n) => (n.name.endsWith(':creationId') ? attrsAt(this.text(slide), n).val : undefined)).find((v) => /^\d+$/.test(v ?? '')) ?? '0';
      this.putComment(part, `<p188:cm ${head}><pc:sldMkLst xmlns:pc="http://schemas.microsoft.com/office/powerpoint/2013/main/command"><pc:docMk/><pc:sldMk cId="${creation}" sldId="${escAttr(slideId)}"/></pc:sldMkLst>${body}</p188:cm>`);
      return;
    }
    const now = new Date();
    const local = new Date(now.getTime() - now.getTimezoneOffset() * 60_000).toISOString().slice(0, -1);
    const thread = to && [...to.found.entries.values()].find((e) => e.thread === to.entry.thread)!;
    const [authorId, idx, second] = thread?.comment.id.split(':') ?? [];
    if (second) throw blocked('Another comment of this slide has the same number in the file, so the answer would stand there. Write a new comment.');
    const parent = thread ? `<p15:parentCm authorId="${authorId}" idx="${idx}"/>` : '';
    // Beside the other ones, as the marks in PowerPoint must not cover each other. An answer stands at its comment.
    const step = 10 + 136 * ((target?.found?.list.length ?? 0) % 20);
    const place = to ? attrsAt(to.xml, kid(to.entry.thread, 'p:pos')) : { x: String(step), y: String(step) };
    const cm = `<p:cm authorId="${author.id}" dt="${local}" idx="${author.next}"><p:pos x="${escAttr(place.x ?? '10')}" y="${escAttr(place.y ?? '10')}"/><p:text>${escText(text)}</p:text><p:extLst><p:ext uri="{C676402C-5697-4E1C-873F-D02D1690AC5C}">` +
      `<p15:threadingInfo xmlns:p15="http://schemas.microsoft.com/office/powerpoint/2012/main" timeZoneBias="${now.getTimezoneOffset()}">${parent}</p15:threadingInfo></p:ext></p:extLst></p:cm>`;
    let part = target?.part;
    if (!part) {
      part = this.parts.freshName('ppt/comments/comment1.xml');
      this.parts.add(part, `${XML_HEAD}<p:cmLst ${PML_ROOT_ATTRS}></p:cmLst>`, `${PML_TYPE}comments+xml`);
      this.parts.addRel(slide, 'comments', part);
    }
    this.putComment(part, cm);
  }

  private putComment(part: string, cm: string): void {
    const xml = this.text(part);
    const root = this.parts.tree(part);
    this.parts.set(part, splice(xml, [insertInto(xml, root, cm, root.kids.find((k) => k.name.endsWith(':extLst')))]));
  }

  /** Does this presentation have the comments of Microsoft 365? */
  private modernComments(): boolean {
    return this.slides().some((s) => this.parts.rels(s.part).some((r) => r.type === 'comments' && /<(?:\w+:)?cmLst\b[^>]*\/powerpoint\/2018\/8\/main"/.test(this.parts.text(r.target) ?? ''))) || this.parts.relTarget(PRESENTATION, 'authors') !== undefined;
  }

  private addModernPart(slide: string): string {
    this.edit(slide);
    const part = this.parts.freshName('ppt/comments/modernComment1.xml');
    this.parts.add(part, `${XML_HEAD}<p188:cmLst xmlns:a="${PML_NAMESPACES.a}" xmlns:r="${REL_NS}" xmlns:p188="${MODERN_COMMENTS}"></p188:cmLst>`, 'application/vnd.ms-powerpoint.comments+xml');
    const rid = this.parts.addRel(slide, `${MODERN_RELS}/comments`, part);
    const xml = this.text(slide);
    const root = this.parts.tree(slide);
    const ext = `<p:ext uri="{6950BFC3-D8DA-4A85-94F7-54DA5524770B}"><p188:commentRel xmlns:p188="${MODERN_COMMENTS}" r:id="${rid}"/></p:ext>`;
    const list = kid(root, 'p:extLst');
    this.parts.set(slide, splice(xml, [list ? insertInto(xml, list, ext) : insertInto(xml, root, `<p:extLst>${ext}</p:extLst>`)]));
    return part;
  }

  /** The author `name` in the list of authors. `next`: the number of the next comment (old form), which is taken. */
  private commentAuthor(name: string, modern: boolean): { id: string; next: number } {
    const initials = name.split(' ').map((w) => Array.from(w)[0] ?? '').slice(0, 4).join('').toUpperCase();
    let part = this.parts.relTarget(PRESENTATION, modern ? 'authors' : 'commentAuthors');
    if (!part) {
      part = modern ? 'ppt/authors.xml' : 'ppt/commentAuthors.xml';
      if (this.parts.has(part)) part = this.parts.freshName(part);
      const root = modern ? `p188:authorLst xmlns:a="${PML_NAMESPACES.a}" xmlns:r="${REL_NS}" xmlns:p188="${MODERN_COMMENTS}"` : `p:cmAuthorLst ${PML_ROOT_ATTRS}`;
      this.parts.add(part, `${XML_HEAD}<${root}></${root.split(' ')[0]}>`, modern ? 'application/vnd.ms-powerpoint.authors+xml' : `${PML_TYPE}commentAuthors+xml`);
      this.parts.addRel(PRESENTATION, modern ? `${MODERN_RELS}/authors` : 'commentAuthors', part);
    }
    const xml = this.text(part);
    const root = this.parts.tree(part);
    if (root.name !== (modern ? 'p188:authorLst' : 'p:cmAuthorLst')) throw blocked(UNKNOWN_COMMENTS);
    const known = root.kids.find((k) => /:(?:cmA|a)uthor$/.test(k.name) && attrsAt(xml, k).name === name);
    if (modern) {
      const id = (known && attrsAt(xml, known).id) ?? newGuid();
      if (!known) this.parts.set(part, splice(xml, [insertInto(xml, root, `<p188:author id="${id}" name="${escAttr(name)}" initials="${escAttr(initials)}" userId="${escAttr(name)}" providerId="None"/>`)]));
      return { id, next: 0 };
    }
    // (A damaged list can lack an author or a number that is used.)
    const used = this.slides().flatMap((s) => this.commentParts(s.part)).flatMap((c) => (c.found && !c.found.modern ? [...c.found.entries.keys()] : [])).map((id) => id.split(':').map(Number));
    const id = known ? attrsAt(xml, known).id ?? '' : String(Math.max(-1, ...root.kids.map((k) => Number(attrsAt(xml, k).id) || 0), ...used.map(([a]) => a || 0)) + 1);
    if (!/^\d+$/.test(id)) throw blocked('The list of authors in this file is damaged. Use another name.');
    const next = Math.max(Number(known && attrsAt(xml, known).lastIdx) || 0, ...used.filter(([a]) => a === Number(id)).map(([, idx]) => idx || 0)) + 1;
    if (Math.max(Number(id), next) > 0xffffffff) throw blocked('The list of authors in this file is damaged. Use another name.');
    this.parts.set(part, splice(xml, [known
      ? { start: known.start, end: known.openEnd, text: withAttrs(xml.slice(known.start, known.openEnd), { lastIdx: next }) }
      : insertInto(xml, root, `<p:cmAuthor id="${id}" name="${escAttr(name)}" initials="${escAttr(initials)}" lastIdx="${next}" clrIdx="${id}"/>`)]));
    return { id, next };
  }

  private editComment(slide: string, id: string, text: string): void {
    const { part, xml, entry } = this.comment(slide, id);
    if (entry.comment.fixed) throw blocked(entry.comment.fixed);
    if (entry.comment.text === text) return;
    const { body } = entry;
    if (body?.name !== 'p:text') {
      const old = body!.kids.filter((k) => k.name === 'a:p');
      this.parts.set(part, splice(xml, old.length > 0 ? [{ start: old[0].start, end: old[old.length - 1].end, text: modernParagraphs(text) }] : [insertInto(xml, body!, modernParagraphs(text))]));
    } else this.parts.set(part, splice(xml, [{ start: body.start, end: body.end, text: `<p:text>${escText(text)}</p:text>` }]));
  }

  private deleteComment(slide: string, id: string): void {
    const { part, rel, xml, found, entry } = this.comment(slide, id);
    const gone = entry.node === entry.thread ? [...found.entries.values()].filter((e) => e.thread === entry.thread && (e === entry || !found.modern)) : [entry];
    const nodes = gone.map(({ node }) => (node.parent?.name.endsWith(':replyLst') && node.parent.kids.length === 1 ? node.parent : node));
    if (found.list.length > 1 || entry.node !== entry.thread) {
      const edits: Splice[] = nodes.map((n) => ({ start: n.start, end: n.end, text: '' }));
      if (!found.modern && entry.node !== entry.thread) {
        // What answers this answer goes to the comment, else it would be one of its own.
        const { authorId, idx } = attrsAt(xml, entry.thread);
        for (const e of found.entries.values()) {
          if (e === entry || e.thread !== entry.thread) continue;
          for (const n of walkNodes(e.node)) {
            const a = attrsAt(xml, n);
            if (n.name.endsWith(':parentCm') && `${a.authorId}:${a.idx}` === id) edits.push({ start: n.start, end: n.openEnd, text: withAttrs(xml.slice(n.start, n.openEnd), { authorId, idx }) });
          }
        }
      }
      return this.parts.set(part, splice(xml, edits));
    }
    // The last one goes with its part.
    const slideXml = this.text(slide);
    const marks = [...walkNodes(this.parts.tree(slide))].filter((n) => n.name.endsWith(':commentRel') && attrsAt(slideXml, n)['r:id'] === rel).map((n) => n.parent!);
    if (marks.length > 0) {
      const next = splice(slideXml, marks.map((n) => (n.parent?.kids.length === 1 ? n.parent : n)).map((n) => ({ start: n.start, end: n.end, text: '' })));
      this.parts.set(slide, next);
    }
    this.parts.removeRels(slide, new Set([rel]));
    this.parts.dropUnreachable(new Set([part.toLowerCase()]));
  }

  // ----- slides -----

  /**
   * Writes a new slide order. `order`: the p:sldId elements in their new order (known refs keep their markup). The sections
   * (p14:sectionLst) are written again: a moved or new slide belongs to the section of the slide before it.
   */
  private writeOrder(order: ReadonlyArray<{ id: string; xml: string; moved: boolean; section?: number }>): void {
    const xml = this.text(PRESENTATION);
    const root = this.parts.tree(PRESENTATION);
    const edits: Splice[] = [];
    const list = kid(root, 'p:sldIdLst');
    const inner = order.map((o) => o.xml).join('');
    if (list) edits.push({ start: list.start, end: list.end, text: inner ? `<p:sldIdLst>${inner}</p:sldIdLst>` : '<p:sldIdLst/>' });
    else {
      const next = root.kids.find((k) => !['p:sldMasterIdLst', 'p:notesMasterIdLst', 'p:handoutMasterIdLst'].includes(k.name));
      edits.push(insertInto(xml, root, `<p:sldIdLst>${inner}</p:sldIdLst>`, next));
    }
    const sections = sectionNode(root);
    if (sections) {
      const lists = sectionLists(sections);
      const prefix = sections.name.split(':')[0];
      const home = new Map<string, number>();
      lists.forEach((l, i) => l.kids.forEach((k) => home.set(attrsAt(xml, k).id ?? '', i)));
      const next = lists.map((): string[] => []);
      let current = 0;
      for (const slide of order) {
        const own = slide.section ?? (slide.moved ? undefined : home.get(slide.id));
        if (own !== undefined) current = own;
        else if (!slide.moved && !home.has(slide.id)) continue; // was in no section before
        next[current]?.push(slide.id);
      }
      lists.forEach((l, i) => {
        const ids = l.kids.map((k) => attrsAt(xml, k).id ?? '');
        if (ids.join() === next[i].join()) return;
        const body = next[i].map((id) => `<${prefix}:sldId id="${id}"/>`).join('');
        edits.push({ start: l.start, end: l.end, text: body ? `<${l.name}>${body}</${l.name}>` : `<${l.name}/>` });
      });
    }
    this.parts.set(PRESENTATION, splice(xml, edits));
  }

  // Sections are addressed by their id (sectionIds).

  private section(id: string): { index: number; node: XNode; all: XNode[]; lst: XNode } {
    const lst = sectionNode(this.parts.tree(PRESENTATION));
    const all = lst?.kids.filter(isSection) ?? [];
    const index = sectionIds(this.text(PRESENTATION), all).indexOf(id);
    if (!lst || index < 0) throw blocked('This section is not in the presentation any more. Nothing was changed.');
    // Every section has its list of slides (the schema asks for it); without it the numbers of writeOrder are wrong.
    if (sectionLists(lst).length !== all.length) throw blocked('The sections of this presentation are damaged. FileStudio does not change them.');
    return { index, node: all[index], all, lst };
  }

  private addSection(from: string, name: string): void {
    const slides = this.slides();
    const { part } = this.slide(from);
    const at = slides.findIndex((s) => s.part === part);
    const xml = this.text(PRESENTATION);
    const root = this.parts.tree(PRESENTATION);
    const make = (p: string, title: string, ids: readonly string[]): string =>
      `<${p}:section name="${escAttr(title)}" id="{${randomUUID().toUpperCase()}}">${ids.length > 0 ? `<${p}:sldIdLst>${ids.map((id) => `<${p}:sldId id="${id}"/>`).join('')}</${p}:sldIdLst>` : `<${p}:sldIdLst/>`}</${p}:section>`;
    const lst = sectionNode(root);
    const current = lst?.kids.filter(isSection) ?? [];
    if (!lst || current.length === 0) {
      const extLst = kid(root, 'p:extLst');
      const old = extLst?.kids.find((k) => attrsAt(xml, k).uri?.toUpperCase() === SECTION_EXT);
      if (!lst && old && old.kids.length > 0) throw blocked('The sections of this presentation are damaged. FileStudio does not change them.');
      const ids = slides.map((s) => s.id);
      const inner = (at > 0 ? make('p14', 'Default Section', ids.slice(0, at)) : '') + make('p14', name, ids.slice(at));
      const list = `<p14:sectionLst xmlns:p14="http://schemas.microsoft.com/office/powerpoint/2010/main">${inner}</p14:sectionLst>`;
      const ext = `<p:ext uri="${SECTION_EXT}">${list}</p:ext>`;
      const edit = lst ? { start: lst.start, end: lst.end, text: list } : old ? { start: old.start, end: old.end, text: ext } : extLst ? insertInto(xml, extLst, ext) : insertInto(xml, root, `<p:extLst>${ext}</p:extLst>`);
      this.parts.set(PRESENTATION, splice(xml, [edit]));
      return;
    }
    const lists = sectionLists(lst);
    if (lists.length !== current.length) throw blocked('The sections of this presentation are damaged. FileStudio does not change them.');
    // As the strip shows the sections: other programs leave slides in no section, in two, or in another order.
    const shown = this.sectionList();
    const home = shown.filter((s) => s.start <= at).length - 1;
    const rest = slides.slice(at, shown[home + 1]?.start).map((s) => s.id);
    const own = new Set(rest);
    const p = lst.name.split(':')[0];
    this.parts.set(PRESENTATION, splice(xml, [
      ...lists.flatMap((l) => l.kids.filter((k) => own.has(attrsAt(xml, k).id ?? '')).map((k) => ({ start: k.start, end: k.end, text: '' }))),
      { start: current[home]?.end ?? current[0].start, end: current[home]?.end ?? current[0].start, text: make(p, name, rest) },
    ]));
  }

  private moveSection(id: string, before: string | null): void {
    const { index, all } = this.section(id);
    const to = before === null ? all.length : this.section(before).index;
    if (to === index || to === index + 1) return;
    const xml = this.text(PRESENTATION);
    const order = all.map((_, i) => i).filter((i) => i !== index);
    order.splice(to > index ? to - 1 : to, 0, index);
    // First the slides in the new order of the sections, then the sections themselves.
    const home = new Map(sectionLists(this.section(id).lst).flatMap((l, i) => l.kids.map((k) => [attrsAt(xml, k).id ?? '', i] as const)));
    const items = this.orderItems();
    let last = -1; // a slide in no section goes with the slide before it
    const rank = (i: (typeof items)[number]): number => { const h = home.get(i.id); return h === undefined ? last : (last = order.indexOf(h)); };
    this.writeOrder(items.map((item) => ({ item, at: rank(item) })).sort((a, b) => a.at - b.at).map((x) => x.item));
    const next = this.section(id);
    const now = this.text(PRESENTATION);
    this.parts.set(PRESENTATION, splice(now, next.all.map((n, i) => ({ start: n.start, end: n.end, text: src(now, next.all[order[i]]) }))));
  }

  private deleteSection(id: string | null, withSlides: boolean): void {
    if (id !== null && withSlides) {
      // The slides the strip shows under its name: a list of another program can name others.
      const { index } = this.section(id);
      const shown = this.sectionList();
      const slides = this.slides().slice(shown[index].start, shown[index + 1]?.start).map((s) => s.part);
      if (slides.length > 0) this.deleteSlides(slides);
    }
    const root = this.parts.tree(PRESENTATION);
    const xml = this.text(PRESENTATION);
    const lst = sectionNode(root);
    if (!lst) return;
    const { index, node, all } = id === null ? { index: 0, node: lst, all: [] } : this.section(id);
    if (all.length <= 1) {
      // The last one: no sections any more, and nothing empty is left in the file.
      let gone = lst;
      while (gone.parent && gone.parent !== root && gone.parent.kids.length === 1) gone = gone.parent;
      this.parts.set(PRESENTATION, splice(xml, [{ start: gone.start, end: gone.end, text: '' }]));
      return;
    }
    const lists = sectionLists(lst);
    const other = lists[index > 0 ? index - 1 : 1];
    const own = lists[index].kids.map((k) => src(xml, k));
    const theirs = other.kids.map((k) => src(xml, k));
    const body = (index > 0 ? [...theirs, ...own] : [...own, ...theirs]).join('');
    this.parts.set(PRESENTATION, splice(xml, [
      { start: node.start, end: node.end, text: '' },
      ...(own.length > 0 ? [{ start: other.start, end: other.end, text: `<${other.name}>${body}</${other.name}>` }] : []),
    ]));
  }

  /** The p:sldId elements as they are, for writeOrder (entries without a slide part stay in place). */
  private orderItems(): Array<{ id: string; xml: string; moved: boolean; part?: string }> {
    const xml = this.text(PRESENTATION);
    const bySlide = new Map(this.slides().map((s) => [s.node, s.part]));
    return (kid(this.parts.tree(PRESENTATION), 'p:sldIdLst')?.kids ?? []).map((node) => ({ id: attrsAt(xml, node).id ?? '', xml: src(xml, node), moved: false, part: bySlide.get(node) }));
  }

  /** Puts new slide parts (already added) into the deck after `after` (null = first). */
  private insertSlides(parts: readonly string[], after: string | null): void {
    this.declarePrefixes(PRESENTATION);
    const rids = parts.map((part) => this.parts.addRel(PRESENTATION, 'slide', part));
    const items = this.orderItems();
    let id = Math.max(255, ...items.map((i) => Number(i.id) || 0), ...[...this.text(PRESENTATION).matchAll(/:sldId\s[^>]*?\bid="(\d+)"/g)].map((m) => Number(m[1])));
    if (id + parts.length >= 0x7fffffff) throw blocked('This presentation has no free slide number.');
    const at = after === null ? 0 : items.findIndex((i) => i.part === after) + 1;
    if (after !== null && at === 0) throw blocked(SLIDE_GONE);
    items.splice(at, 0, ...rids.map((rid) => ({ id: String(++id), xml: `<p:sldId id="${id}" r:id="${rid}"/>`, moved: true })));
    this.writeOrder(items);
  }

  private addSlide(after: string | null, layoutId: string | undefined): string {
    const layouts = this.layouts();
    const deck = this.slides();
    let layout = layouts.find((l) => l.part === layoutId);
    if (layoutId !== undefined && !layout) throw blocked('This slide layout is not in the presentation any more.');
    if (!layout) {
      const near = after ?? deck[0]?.part;
      const like = layouts.find((l) => l.part === (near && this.parts.relTarget(near, 'slideLayout')));
      // After a title or section slide comes a content slide, as in PowerPoint.
      layout = like && !['title', 'secHead'].includes(like.type) ? like : (layouts.find((l) => l.type === 'obj' && (!like || l.master === like.master)) ?? like ?? layouts[0]);
    }
    if (!layout) throw blocked('This presentation has no slide layout to make a slide from.');
    const xml = this.text(layout.part);
    let id = 1;
    const shapes = (path(this.parts.tree(layout.part), 'p:cSld', 'p:spTree')?.kids ?? []).flatMap((node) => {
      const ph = node.name === 'p:sp' ? placeholderOf(node) : undefined;
      if (!ph) return [];
      const a = attrsAt(xml, ph);
      if (['dt', 'ftr', 'sldNum', 'hdr'].includes(a.type)) return [];
      id++;
      const name = (attrsAt(xml, path(node, 'p:nvSpPr', 'p:cNvPr')).name ?? 'Placeholder').replace(/\s*\d+$/, '');
      const tag = withAttrs('<p:ph/>', { type: a.type, orient: a.orient, sz: a.sz, idx: a.idx });
      return [
        `<p:sp><p:nvSpPr><p:cNvPr id="${id}" name="${escAttr(`${name} ${id - 1}`)}"/><p:cNvSpPr><a:spLocks noGrp="1"/></p:cNvSpPr><p:nvPr>${tag}</p:nvPr></p:nvSpPr>` +
          '<p:spPr/><p:txBody><a:bodyPr/><a:lstStyle/><a:p><a:endParaRPr/></a:p></p:txBody></p:sp>',
      ];
    });
    const part = this.parts.freshName('ppt/slides/slide1.xml');
    this.parts.add(
      part,
      `${XML_HEAD}<p:sld ${PML_ROOT_ATTRS}><p:cSld><p:spTree>${GROUP_HEAD}${shapes.join('')}</p:spTree></p:cSld><p:clrMapOvr><a:masterClrMapping/></p:clrMapOvr></p:sld>`,
      SLIDE_CONTENT_TYPE,
    );
    this.parts.addRel(part, 'slideLayout', layout.part);
    this.insertSlides([part], after);
    return part;
  }

  private pickSlides(ids: readonly string[]): DeckSlideRef[] {
    const picked = new Set(ids.map((id) => this.slide(id).part));
    return this.slides().filter((s) => picked.has(s.part));
  }

  /** Copies go after the last of the picked slides. Returns the first copy. */
  private async duplicateSlides(ids: readonly string[]): Promise<string> {
    const picked = this.pickSlides(ids);
    const copies: string[] = [];
    for (const { part } of picked) {
      const lock = this.slideLock(part);
      if (lock) throw blocked(lock);
      const copy = await this.parts.copyPart(part);
      // The copy has its own creation id, and no comments.
      this.ownNumbers(copy);
      copies.push(copy);
    }
    this.insertSlides(copies, picked[picked.length - 1].part);
    return copies[0];
  }

  private ownNumbers(copy: string): void {
    const xml = this.text(copy);
    const edits: Splice[] = [];
    for (const node of walkNodes(this.parts.tree(copy))) {
      if (node.name.endsWith(':creationId') && /^\d+$/.test(attrsAt(xml, node).val ?? '')) {
        edits.push({ start: node.start, end: node.openEnd, text: withAttrs(xml.slice(node.start, node.openEnd), { val: otherNumber(attrsAt(xml, node).val, copy) }) });
      } else if (node.name.endsWith(':commentRel') && node.parent?.name.endsWith(':ext')) {
        edits.push({ start: node.parent.start, end: node.parent.end, text: '' });
      }
    }
    const next = splice(xml, edits).replace(/<p:extLst>\s*<\/p:extLst>/g, '');
    if (next !== xml) this.parts.set(copy, next);
  }

  // ----- slides of another presentation -----

  private sourceOf(id: string): { id: string; parts: DeckParts } {
    if (this.source?.id !== id) throw blocked('The other presentation is not open any more. Choose it again.');
    return this.source;
  }

  private async openSource(id: string, data: Uint8Array): Promise<PptxSourceView> {
    if (Buffer.from(data.subarray(0, 8)).toString('hex') === 'd0cf11e0a1b11ae1') throw blocked('Slides of that file cannot be inserted: it is protected with a password, or it is an old .ppt file.');
    let parts: DeckParts;
    try {
      parts = await openDeckParts(data, undefined, true);
    } catch (err) {
      if (err instanceof EngineRefusal) throw blocked(err.message.replace('This presentation cannot be edited', 'Slides of that file cannot be inserted'));
      throw err;
    }
    this.source = { id, parts };
    const xml = parts.text(PRESENTATION)!;
    const size = attrsAt(xml, kid(parts.tree(PRESENTATION), 'p:sldSz'));
    return {
      id,
      width: (Number(size.cx) || 9144000) / EMU_PER_PT,
      height: (Number(size.cy) || 6858000) / EMU_PER_PT,
      slides: deckSlides(parts).map(({ part }) => {
        const slide = parts.text(part) ?? '';
        const locked = this.slideLock(part, parts) ?? (cannotImport(slide) ? NOT_IMPORTED : undefined);
        return { id: part, title: slideTitle(slide), hidden: isHiddenSlide(slide), own: !locked && !this.likeLayout(parts, part), ...(locked ? { locked } : {}) };
      }),
    };
  }

  /** The layout of this presentation that is of the same kind and has a place for every placeholder of the other slide. */
  private likeLayout(from: DeckParts, slide: string): string | undefined {
    const theirs = from.relTarget(slide, 'slideLayout');
    const like = this.layouts(from).find((l) => l.part === theirs);
    const main = this.masters()[0];
    if (!like) return undefined;
    const xml = from.text(slide)!;
    const phs = [...walkNodes(from.tree(slide))].filter((n) => n.name === 'p:ph').map((n) => attrsAt(xml, n)).filter((a) => !['dt', 'ftr', 'sldNum', 'hdr'].includes(a.type));
    const kind = (type = 'obj'): string => (/^(?:title|ctrTitle)$/.test(type) ? 'title' : type);
    const fits = (part: string): boolean => {
      const text = this.text(part);
      const places = [...text.matchAll(/<p:ph\b[^>]*>/g)].map((m) => attrsOf(m[0]));
      return phs.every((a) => places.some((b) => kind(a.type) === kind(b.type) && (a.idx === b.idx || kind(a.type) === 'title')));
    };
    const mine = this.layouts().filter((l) => l.master === main);
    return [mine.filter((l) => l.name === like.name && l.type === like.type), mine.filter((l) => l.type === like.type && l.type !== 'cust'), mine.filter((l) => l.name === like.name)].flat().find((l) => fits(l.part))?.part;
  }

  private async importSlides(op: Extract<PptxEditOp, { kind: 'slideImport' }>): Promise<string> {
    const { parts: from } = this.sourceOf(op.source);
    if (op.after !== null) this.slide(op.after);
    const picked = deckSlides(from).map((s) => s.part).filter((part) => op.slides.includes(part));
    if (picked.length !== op.slides.length) throw invalid('slides');
    /** Lower-case name there -> name here. */
    const made = new Map<string, string>();
    const copies: string[] = [];
    // First the names, so that links between the slides lead to the copies.
    for (const part of picked) {
      const lock = this.slideLock(part, from);
      if (lock) throw blocked(lock);
      if (cannotImport(from.text(part)!)) throw blocked(NOT_IMPORTED);
      const copy = this.parts.freshName('ppt/slides/slide1.xml');
      this.parts.set(copy, from.text(part)!); // takes the name
      made.set(part.toLowerCase(), copy);
      copies.push(copy);
    }
    for (const [i, part] of picked.entries()) {
      const theirs = from.relTarget(part, 'slideLayout');
      if (!theirs) throw blocked('A slide of that file has no layout. It cannot be inserted here.');
      const layouts = new Map(made);
      const like = op.keepLook ? undefined : this.likeLayout(from, part);
      if (like) layouts.set(theirs.toLowerCase(), like);
      else if (!made.has(theirs.toLowerCase())) {
        await this.importMaster(from, from.relTarget(theirs, 'slideMaster'), made);
        for (const [key, value] of made) if (!layouts.has(key)) layouts.set(key, value);
      }
      await this.importPart(from, part, layouts, copies[i]);
      for (const [key, value] of layouts) if (key !== theirs.toLowerCase()) made.set(key, value);
      this.ownNumbers(copies[i]);
    }
    this.importTableStyles(from, copies);
    this.insertSlides(copies, op.after);
    for (const [i, part] of picked.entries()) {
      const notes = this.notesPlain(part, from);
      if (notes) this.setNotes(copies[i], notes.replaceAll(OBJECT_CHAR, ''));
    }
    return copies[0];
  }

  /**
   * Copies a part of another presentation with everything below it. `made`: what is here already. Comments and the notes page stay
   * behind (the notes come as text), and so does a link to a slide that does not come along.
   */
  private async importPart(from: DeckParts, name: string, made: Map<string, string>, as?: string): Promise<string> {
    const key = name.toLowerCase();
    const known = made.get(key);
    if (known && !as) return known;
    const copy = as ?? this.parts.freshName(name);
    made.set(key, copy);
    const real = from.realName(name);
    const text = isTextPart(real) ? from.text(real) : undefined;
    // (A copy: the bytes of an uncompressed part are a piece of the whole file, which would stay in memory with it.)
    const data = text ?? (await from.bytes(real).then((b) => b && new Uint8Array(b), () => null));
    if (!data) throw blocked(`A part of that file (${name}) is ${data === null ? 'damaged' : 'missing'}. The slide cannot be inserted.`);
    this.parts.set(copy, null);
    this.parts.add(copy, data, from.contentType(real) ?? 'application/octet-stream');
    const relsXml = from.text(relsOf(real));
    if (relsXml === undefined) return copy;
    const edits: Splice[] = [];
    const dead = new Set<string>();
    const missing = new Map<string, string>();
    for (const node of parseXmlTree(relsXml).kids) {
      const [rel] = readRels(real, src(relsXml, node));
      if (!rel || rel.external) continue;
      const drop = ['comments', 'notesSlide'].includes(rel.type) || !from.has(rel.target) || (rel.type === 'slide' && !made.has(rel.target.toLowerCase()));
      if (drop) {
        if (rel.type === 'slide') dead.add(rel.id);
        else if (!from.has(rel.target)) missing.set(rel.id, rel.target);
        edits.push({ start: node.start, end: node.end, text: '' });
      } else edits.push({ start: node.start, end: node.openEnd, text: withAttrs(relsXml.slice(node.start, node.openEnd), { Target: relativeTarget(copy, await this.importPart(from, rel.target, made)) }) });
    }
    this.parts.set(relsOf(copy), splice(relsXml, edits));
    if (missing.size > 0) {
      const used = [...(text ?? '').matchAll(/\sr:\w+="([^"]+)"/g)].find((m) => missing.has(m[1]));
      if (used) throw blocked(`A part of that file (${missing.get(used[1])}) is missing. The slide cannot be inserted.`);
    }
    if (dead.size > 0) {
      const xml = this.text(copy);
      const links = [...walkNodes(this.parts.tree(copy))].filter((n) => dead.has(attrsAt(xml, n)['r:id'] ?? ''));
      if (links.some((n) => !/^a:hlink/.test(n.name))) throw blocked(NOT_IMPORTED);
      this.parts.set(copy, splice(xml, links.map((n) => ({ start: n.start, end: n.openEnd, text: withAttrs(xml.slice(n.start, n.openEnd), { 'r:id': '', action: 'ppaction://noaction' }) }))));
    }
    return copy;
  }

  /** A master with its theme and layouts: the same one when it is here already, else a copy at the end of the list. */
  private async importMaster(from: DeckParts, master: string | undefined, made: Map<string, string>): Promise<void> {
    if (!master) throw blocked('A slide of that file has no slide master. It cannot be inserted here.');
    for (const mine of this.masters()) {
      const same = await this.sameMaster(from, master, mine);
      if (!same) continue;
      for (const [theirs, own] of same) made.set(theirs.toLowerCase(), own);
      return;
    }
    const copy = await this.importPart(from, master, made);
    this.declarePrefixes(PRESENTATION);
    // Masters and layouts share one row of numbers.
    let id = 0x7fffffff;
    for (const name of [PRESENTATION, ...this.masters()]) {
      for (const m of this.text(name).matchAll(/<p:sld(?:Master|Layout)Id\s[^>]*?\bid="(\d+)"/g)) id = Math.max(id, Number(m[1]));
    }
    const own = id + 1;
    if (own + 1000 > 0xffffffff) throw blocked('This presentation has no free number for a slide master.');
    id = own;
    this.parts.set(copy, this.text(copy).replace(/<p:sldLayoutId\s[^>]*>/g, (tag) => withAttrs(tag, { id: ++id })));
    const rid = this.parts.addRel(PRESENTATION, 'slideMaster', copy);
    const xml = this.text(PRESENTATION);
    const root = this.parts.tree(PRESENTATION);
    const entry = `<p:sldMasterId id="${own}" r:id="${rid}"/>`;
    const list = kid(root, 'p:sldMasterIdLst');
    this.parts.set(PRESENTATION, splice(xml, [list ? insertInto(xml, list, entry) : insertInto(xml, root, `<p:sldMasterIdLst>${entry}</p:sldMasterIdLst>`, root.kids[0])]));
  }

  /** The layouts there and here when both masters are the same with everything below them. */
  private async sameMaster(from: DeckParts, theirs: string, mine: string): Promise<Array<[string, string]> | undefined> {
    const pairs: Array<[string, string]> = [];
    const seen = new Set<string>();
    const same = async (a: string, b: string): Promise<boolean> => {
      if (seen.has(a.toLowerCase())) return true;
      seen.add(a.toLowerCase());
      pairs.push([a, b]);
      const plain = (xml: string): string => xml.replace(/<p:sldLayoutId\s[^>]*>/g, (tag) => withAttrs(tag, { id: null }));
      const [x, y] = [from.text(a), this.parts.text(b)];
      if (x === undefined || y === undefined) {
        const [p, q] = [await from.bytes(a), await this.parts.bytes(b)];
        if (!p || !q || Buffer.compare(p, q) !== 0) return false;
      } else if (plain(x) !== plain(y)) return false;
      const [r, s] = [from.rels(a), this.parts.rels(b)];
      if (r.length !== s.length) return false;
      for (const rel of r) {
        const other = s.find((t) => t.id === rel.id);
        if (!other || other.type !== rel.type || other.external !== rel.external) return false;
        if (rel.external ? other.target !== rel.target : !(await same(rel.target, other.target))) return false;
      }
      return true;
    };
    return (await same(theirs, mine)) ? pairs : undefined;
  }

  /** Styles the copied tables use and this presentation does not describe. */
  private importTableStyles(from: DeckParts, slides: readonly string[]): void {
    const used = new Set(slides.flatMap((s) => [...this.text(s).matchAll(/<a:tableStyleId>([^<]+)</g)].map((m) => m[1].trim().toUpperCase())));
    const theirs = from.relTarget(PRESENTATION, 'tableStyles');
    const xml = theirs && from.text(theirs);
    if (used.size === 0 || !theirs || !xml) return;
    const mine = this.tableStyles();
    const idOf = (text: string, node: XNode): string => (attrsAt(text, node).styleId ?? '').toUpperCase();
    const own = this.text(mine);
    const root = this.parts.tree(mine);
    const have = new Set(root.kids.map((k) => idOf(own, k)));
    const more = from.tree(theirs).kids.filter((k) => used.has(idOf(xml, k)) && !have.has(idOf(xml, k))).map((k) => src(xml, k)).join('');
    if (more) this.parts.set(mine, splice(own, [insertInto(own, root, more)]));
  }

  private deleteSlides(ids: readonly string[]): void {
    const picked = this.pickSlides(ids);
    if (picked.length >= this.slides().length) throw blocked('A presentation needs at least one slide.');
    const gone = new Set(picked.map((s) => s.part.toLowerCase()));
    const numbers = new Set(picked.map((s) => s.id));
    const rids = new Set(picked.map((s) => s.rid));
    const candidates = new Set<string>();
    const goneNotes = new Set(picked.map((s) => (this.parts.relTarget(s.part, 'notesSlide') ?? '').toLowerCase()));
    for (const { part } of picked) for (const name of this.parts.reachable(part)) candidates.add(name);
    // Links to the deleted slides from the parts that stay.
    for (const name of this.parts.names()) {
      const m = /^(.*\/)_rels\/([^/]+)\.rels$/i.exec(name);
      const owner = m && m[1] + m[2];
      if (!owner || !/\.xml$/i.test(owner) || gone.has(owner.toLowerCase()) || goneNotes.has(owner.toLowerCase()) || owner.toLowerCase() === PRESENTATION) continue;
      const dead = new Set(this.parts.rels(owner).filter((r) => !r.external && r.type === 'slide' && gone.has(r.target.toLowerCase())).map((r) => r.id));
      if (dead.size === 0) continue;
      const xml = this.parts.text(owner);
      const isViewState = owner.toLowerCase() === VIEW_PROPS;
      if (xml === undefined || (!isViewState && !/^ppt\/(?:slides|slideLayouts|slideMasters|notesSlides)\//i.test(owner))) {
        throw blocked('Another part of the presentation leads to this slide. FileStudio cannot delete it safely.');
      }
      const edits: Splice[] = [];
      for (const node of walkNodes(this.parts.tree(owner))) {
        const a = attrsAt(xml, node);
        if (!Object.entries(a).some(([k, v]) => k.startsWith('r:') && dead.has(v))) continue;
        if (isViewState && node.name === 'p:sld' && node.parent?.name === 'p:sldLst') {
          edits.push({ start: node.start, end: node.end, text: '' }); // collapsed in the outline view
          continue;
        }
        if (!/^a:hlink(?:Click|MouseOver|Hover)$/.test(node.name)) throw blocked('Another slide shows a preview of this slide (Zoom). FileStudio cannot delete it safely.');
        edits.push({ start: node.start, end: node.openEnd, text: withAttrs(xml.slice(node.start, node.openEnd), { 'r:id': '', action: 'ppaction://noaction' }) });
      }
      this.parts.set(owner, splice(xml, edits));
      this.parts.removeRels(owner, dead);
    }
    for (const { part } of this.slides()) {
      if (!gone.has(part.toLowerCase()) && [...(this.parts.text(part) ?? '').matchAll(/<\w+:sldZmObj\b[^>]*\bsldId="(\d+)"/g)].some((m) => numbers.has(m[1]))) {
        throw blocked('Another slide shows a preview of this slide (Zoom). FileStudio cannot delete it safely.');
      }
    }
    this.writeOrder(this.orderItems().filter((i) => !numbers.has(i.id)));
    // Custom shows name slides by relationship id.
    const xml = this.text(PRESENTATION);
    const shows = kid(this.parts.tree(PRESENTATION), 'p:custShowLst');
    const entries = shows ? [...walkNodes(shows)].filter((n) => n.name === 'p:sld' && rids.has(attrsAt(xml, n)['r:id'] ?? '')) : [];
    if (entries.length > 0) this.parts.set(PRESENTATION, splice(xml, entries.map((n) => ({ start: n.start, end: n.end, text: '' }))));
    this.parts.removeRels(PRESENTATION, rids);
    this.parts.dropUnreachable(candidates);
  }

  private moveSlides(ids: readonly string[], before: string | null, into?: string): void {
    const section = into === undefined ? undefined : this.section(into).index;
    const picked = new Set(this.pickSlides(ids).map((s) => s.part));
    const items = this.orderItems();
    if (before !== null) this.slide(before);
    // `before` may be one of the moved slides: the next one that stays counts.
    let at = before === null ? items.length : items.findIndex((i) => i.part === before);
    while (at < items.length && items[at].part !== undefined && picked.has(items[at].part!)) at++;
    const stay = items.filter((i) => i.part === undefined || !picked.has(i.part));
    const anchor = at < items.length ? stay.indexOf(items[at]) : stay.length;
    const next = [...stay.slice(0, anchor), ...items.filter((i) => i.part !== undefined && picked.has(i.part)).map((i) => ({ ...i, moved: true, section })), ...stay.slice(anchor)];
    if (section === undefined && next.every((item, i) => item.id === items[i].id)) return;
    this.writeOrder(next);
  }

  private setBackground(slide: string, color: PptxColor | null): void {
    this.edit(slide);
    const xml = this.text(slide);
    const cSld = kid(this.parts.tree(slide), 'p:cSld')!;
    const old = kid(cSld, 'p:bg');
    const bg = color === null ? '' : `<p:bg><p:bgPr>${solidFill(color)}<a:effectLst/></p:bgPr></p:bg>`;
    if (!old && !bg) return;
    this.parts.set(slide, splice(xml, [old ? { start: old.start, end: old.end, text: bg } : insertInto(xml, cSld, bg, cSld.kids[0])]));
    this.pruneRels(slide, xml);
  }

  // ----- objects -----

  private resizeSlides(op: Extract<PptxEditOp, { kind: 'slideSize' }>): void {
    const { parts } = this;
    const old = this.size();
    const from = { cx: Math.round(old.width * EMU_PER_PT), cy: Math.round(old.height * EMU_PER_PT) };
    const to = { cx: Math.round(op.width * EMU_PER_PT), cy: Math.round(op.height * EMU_PER_PT) };
    if (from.cx === to.cx && from.cy === to.cy) return;
    const scale = op.scale ? Math.min(to.cx / from.cx, to.cy / from.cy) : 1;
    const m: Resize = { from, to, scale, dx: (to.cx - from.cx * scale) / 2, dy: (to.cy - from.cy * scale) / 2 };
    const resize = (part: string, kind: ResizeKind): void => parts.set(part, resizedPart(this.text(part), parts.tree(part), m, kind));
    const deck = this.slides();
    deck.forEach(({ part }, i) => {
      if (this.slideLock(part)) throw blocked(`Slide ${i + 1} is damaged or written in a way FileStudio cannot edit. The slide size was not changed.`);
    });
    const masters = this.masters();
    const layouts = this.layouts().map((l) => l.part);
    for (const [list, name] of [[masters, 'p:sldMaster'], [layouts, 'p:sldLayout']] as const) {
      for (const part of list) if (!isKnownPml(this.text(part), name, parts.tree(part))) throw blocked('A layout of this presentation is written in a way FileStudio cannot edit. The slide size was not changed.');
    }
    for (const { part } of deck) resize(part, 'slide');
    for (const part of layouts) resize(part, 'layout');
    for (const part of masters) resize(part, 'master');
    for (const name of parts.names()) {
      const kind = /^ppt\/diagrams\/drawing[^/]*\.xml$/i.test(name) ? 'drawing' : /^ppt\/charts\/chart[^/]*\.xml$/i.test(name) ? 'chart' : undefined;
      if (kind && scale !== 1 && parts.text(name) !== undefined && this.canRead(name)) resize(name, kind);
      if (/^ppt\/notes(?:Masters|Slides)\/[^/]+\.xml$/i.test(name)) this.resizeNotesPicture(name, to.cx / to.cy);
    }
    for (const { part } of deck) {
      for (const c of this.commentParts(part)) {
        if (!c.found || c.found.modern) continue;
        const places = [...c.found.entries.values()].flatMap((e) => kid(e.node, 'p:pos') ?? []);
        this.parts.set(c.part, splice(c.xml, places.map((n) => {
          const a = attrsAt(c.xml, n);
          const at = (v: string | undefined, d: number): number => Math.round((Number(v) || 0) * scale + d / (914400 / 576));
          return { start: n.start, end: n.openEnd, text: withAttrs(c.xml.slice(n.start, n.openEnd), { x: at(a.x, m.dx), y: at(a.y, m.dy) }) };
        })));
      }
    }
    if (scale !== 1) this.resizeDefaultText(m);
    const xml = this.text(PRESENTATION);
    const root = parts.tree(PRESENTATION);
    const node = kid(root, 'p:sldSz');
    const set = { ...to, type: to.cx === 9144000 && to.cy === 6858000 ? 'screen4x3' : null };
    parts.set(PRESENTATION, splice(xml, [node
      ? { start: node.start, end: node.openEnd, text: withAttrs(xml.slice(node.start, node.openEnd), set) }
      : insertInto(xml, root, withAttrs('<p:sldSz/>', set), kid(root, 'p:notesSz'))]));
  }

  private canRead(part: string): boolean {
    try {
      return !!this.parts.tree(part);
    } catch {
      return false; // damaged: it stays as it is
    }
  }

  /** Text without a size anywhere has the one of the presentation, which is 18 points when it is not written. */
  private resizeDefaultText(m: Resize): void {
    this.declarePrefixes(PRESENTATION); // (first: the places below are those of the text after it)
    let xml = this.text(PRESENTATION);
    const old = kid(this.parts.tree(PRESENTATION), 'p:defaultTextStyle');
    if (old) this.parts.set(PRESENTATION, (xml = resizedPart(xml, old, m, 'chart')));
    const root = this.parts.tree(PRESENTATION);
    const node = kid(root, 'p:defaultTextStyle');
    const el = new XEl(node ? src(xml, node) : '<p:defaultTextStyle/>');
    const order = ['a:defPPr', ...Array.from({ length: 9 }, (_v, i) => `a:lvl${i + 1}pPr`), 'a:extLst'];
    for (const name of order.slice(1, 10)) {
      const level = new XEl(el.get(name) ?? `<${name}/>`);
      const run = new XEl(level.get('a:defRPr') ?? '<a:defRPr/>');
      if (attrsOf(run.open).sz !== undefined) continue;
      run.attrs({ sz: Math.round(1800 * m.scale) });
      el.remove(name).add(level.remove('a:defRPr').add(run.toString(), PPR_ORDER).toString(), order);
    }
    const after = root.kids.find((k) => k.name === 'p:modifyVerifier' || k.name === 'p:extLst');
    if (!node) return this.parts.set(PRESENTATION, splice(xml, [insertInto(xml, root, el.toString(), after)]));
    this.parts.set(PRESENTATION, splice(xml, [{ start: node.start, end: node.end, text: el.toString() }]));
  }

  /** The picture of the slide on a notes page keeps its height and gets the shape of the slide. */
  private resizeNotesPicture(part: string, ratio: number): void {
    const xml = this.parts.text(part);
    let tree: XNode | undefined;
    try {
      tree = xml === undefined ? undefined : path(this.parts.tree(part), 'p:cSld', 'p:spTree');
    } catch {
      // damaged: it stays as it is
    }
    const page = Number(attrsAt(this.text(PRESENTATION), kid(this.parts.tree(PRESENTATION), 'p:notesSz')).cx) || 6858000;
    for (const node of tree?.kids ?? []) {
      const box = node.name === 'p:sp' && attrsAt(xml!, placeholderOf(node)).type === 'sldImg' ? readBox(xml!, xfrmOf(node)) : undefined;
      if (!box) continue;
      const w = Math.min(box.h * ratio, page * 0.8);
      const h = w / ratio;
      this.parts.set(part, splice(xml!, writeBox(xml!, node, { ...box, x: box.x + (box.w - w) / 2, y: box.y + (box.h - h) / 2, w, h })));
      return;
    }
  }

  private setGeometry(op: Extract<PptxEditOp, { kind: 'geometry' }>): void {
    if (new Set(op.items.map((i) => i.shape)).size !== op.items.length) throw invalid('items');
    const shapes = this.edit(op.slide);
    const { xml } = shapes;
    const edits: Splice[] = [];
    const picked = new Set(op.items.map((i) => this.shape(shapes, i.shape)));
    for (const shape of picked) for (let p = shape.parent; p; p = p.parent) if (picked.has(p)) throw invalid('items');
    const boxes = new Map<ShapeEntry, Box>();
    for (const item of op.items) {
      const shape = shapes.byId.get(item.shape)!;
      const { node } = shape;
      if (node.name === 'mc:AlternateContent') throw blocked('FileStudio keeps this object as it is. It cannot be moved here.');
      const spaces = spacesOf(xml, shape);
      const own = this.boxOf(op.slide, xml, node);
      const old = own && spaces?.reduce((b, g) => outOfGroup(g, b), own);
      if (!own || !old || !spaces) throw blocked('This object has no position in the file. It cannot be moved here.');
      const emu = (v: number | undefined, was: number): number => (v === undefined || Math.abs(v * EMU_PER_PT - was) < 7 ? was : Math.round(v * EMU_PER_PT));
      const rot = item.rot === undefined ? old.rot : ((Math.round(item.rot * 60000) % 21600000) + 21600000) % 21600000;
      const box: Box = { x: emu(item.x, old.x), y: emu(item.y, old.y), w: emu(item.w, old.w), h: emu(item.h, old.h), rot, flipH: item.flipH ?? old.flipH, flipV: item.flipV ?? old.flipV };
      if ((Object.keys(box) as Array<keyof Box>).every((k) => box[k] === old[k])) continue;
      const locks = shapeLocks(xml, node);
      const moved = box.x !== old.x || box.y !== old.y;
      const sized = box.w !== old.w || box.h !== old.h;
      const isTurned = box.rot !== old.rot;
      if ((moved && isSet(locks.noMove)) || (sized && isSet(locks.noResize)) || (isTurned && isSet(locks.noRot))) throw blocked('This object is locked in the presentation.');
      const inner = [...spaces].reverse().reduce((b, g) => intoGroup(g, b), box);
      const table = tableOf(node);
      if (node.name === 'p:graphicFrame' && (isTurned || box.flipH !== old.flipH || box.flipV !== old.flipV)) throw blocked('A table or chart cannot be turned.');
      if (table && sized) {
        // Column widths and row heights are the real size of a table.
        const scale = (nodes: XNode[], attr: string, to: number): void => {
          const sizes = nodes.map((n) => Number(attrsAt(xml, n)[attr]) || 0);
          const sum = sizes.reduce((a, b) => a + b, 0);
          if (!(sum > 0) || !(to > 0)) throw blocked('A table needs a width and a height.');
          let used = 0;
          let done = 0;
          nodes.forEach((n, i) => {
            done += sizes[i];
            const end = Math.round((done / sum) * to);
            edits.push({ start: n.start, end: n.openEnd, text: withAttrs(xml.slice(n.start, n.openEnd), { [attr]: end - used }) });
            used = end;
          });
        };
        if (box.w !== old.w) scale(kid(table, 'a:tblGrid')?.kids.filter((k) => k.name === 'a:gridCol') ?? [], 'w', inner.w);
        if (box.h !== old.h) scale(table.kids.filter((k) => k.name === 'a:tr'), 'h', inner.h);
      }
      if (node.name === 'p:grpSp' && sized && (box.w === 0 || box.h === 0)) throw blocked('A group needs a width and a height.');
      boxes.set(shape, inner);
    }
    this.parts.set(op.slide, splice(xml, [...edits, ...placeShapes(shapes, boxes)]));
    this.followLines(op.slide, shapes, new Map(op.items.map((i) => [i.shape, i])));
  }

  /**
   * The lines attached to a shape that moved go with it. `lines`: the lines the user changed; an end that is not at its shape any
   * more is loose, and `start` / `end` attach it again. `before`: the shapes before the change.
   */
  private followLines(slide: string, before: SlideShapes | undefined, lines: ReadonlyMap<string, { start?: PptxGlue | null; end?: PptxGlue | null }>): void {
    const shapes = this.shapes(slide);
    const { xml, byId } = shapes;
    const boxIn = (all: SlideShapes, id: string): Box | undefined => {
      const shape = all.byId.get(id);
      const spaces = shape && spacesOf(all.xml, shape);
      const own = shape && this.boxOf(slide, all.xml, shape.node);
      return own && spaces?.reduce((b, g) => outOfGroup(g, b), own);
    };
    const boxes = new Map<ShapeEntry, Box>();
    const edits: Splice[] = [];
    for (const line of shapes.list) {
      const asked = lines.get(line.id);
      if (line.node.name !== 'p:cxnSp') {
        if (asked?.start || asked?.end) throw invalid('start');
        continue;
      }
      const props = path(line.node, 'p:nvCxnSpPr', 'p:cNvCxnSpPr');
      const box = props && boxIn(shapes, line.id);
      if (!box) continue;
      // The user took one end: the other one stays at its shape (the page may not know yet where that is), and an elbow finds its way again.
      const pulled = asked?.start !== undefined || asked?.end !== undefined;
      let changed = pulled;
      const glue = new Map<string, string>();
      const ends = (['start', 'end'] as const).map((end) => {
        const at = pointIn(box, end === 'start' ? 0 : 1, end === 'start' ? 0 : 1);
        const name = end === 'start' ? 'a:stCxn' : 'a:endCxn';
        const old = kid(props, name);
        const wish = asked?.[end];
        const write = (text: string): void => void glue.set(name, text);
        if (wish) {
          const target = byId.get(wish.shape);
          const site = target && target !== line ? connectionSites(xml, target.node)?.[wish.site] : undefined;
          const to = site && boxIn(shapes, wish.shape);
          if (!site || !to) throw blocked('A line cannot be attached to this place.');
          write(`<${name} id="${wish.shape}" idx="${wish.site}"/>`);
          return { at: pointIn(to, ...site), way: sideOf(to, ...site) };
        }
        if (wish === null) {
          if (old) write('');
          return { at };
        }
        const { id = '' } = attrsAt(xml, old);
        const now = old && boxIn(shapes, id);
        const was = old && before && boxIn(before, id);
        if (!now) return { at };
        // (The place in the box before is where the line touched the shape, also for shapes whose sites are not known here.)
        const place = placeIn(was ?? now, before && (!asked || pulled) ? pointIn(boxIn(before, line.id) ?? box, end === 'start' ? 0 : 1, end === 'start' ? 0 : 1) : at);
        const to = pointIn(now, ...place);
        const way = sideOf(now, ...place);
        if (asked && !pulled) {
          const stood = before && boxIn(before, line.id);
          const point = stood && pointIn(stood, end === 'start' ? 0 : 1, end === 'start' ? 0 : 1);
          const wanted = point && was ? pointIn(now, ...placeIn(was, point)) : to;
          if (Math.hypot(wanted[0] - at[0], wanted[1] - at[1]) > 13) {
            write('');
            return { at };
          }
          return { at, way };
        }
        if (Math.hypot(to[0] - at[0], to[1] - at[1]) > 13) changed = true;
        return { at: to, way };
      });
      if (glue.size > 0) {
        const el = new XEl(src(xml, props)).remove(...glue.keys());
        for (const text of glue.values()) if (text) el.add(text, ['a:cxnSpLocks', 'a:stCxn', 'a:endCxn', 'a:extLst']);
        edits.push({ start: props.start, end: props.end, text: el.toString() });
      }
      if (!changed) continue;
      const geom = path(line.node, 'p:spPr', 'a:prstGeom');
      const prst = attrsAt(xml, geom).prst ?? '';
      const kind = /^(bent|curved)Connector[2-5]$/.exec(prst)?.[1];
      const [a, b] = ends;
      const next = kind ? routeLine(a, b) : { ...boxBetween(a.at, b.at), rot: 0 };
      if (kind && geom && 'corners' in next) {
        const name = `${kind}Connector${next.corners}`;
        // The user's own middle of a simple line stays.
        const keep = name === prst && next.adj.length === 0 && [...walkNodes(geom)].every((n) => n.name !== 'a:gd' || /^val \d{1,5}$/.test(attrsAt(xml, n).fmla ?? ''));
        if (!keep) edits.push({ start: geom.start, end: geom.end, text: `<a:prstGeom prst="${name}"><a:avLst>${next.adj.map((v, i) => `<a:gd name="adj${i + 1}" fmla="val ${v}"/>`).join('')}</a:avLst></a:prstGeom>` });
      }
      const { x, y, w, h, rot, flipH, flipV } = next;
      boxes.set(line, [...spacesOf(xml, line)!].reverse().reduce((q, g) => intoGroup(g, q), { x, y, w, h, rot, flipH, flipV }));
    }
    if (edits.length > 0 || boxes.size > 0) this.parts.set(slide, splice(xml, [...edits, ...placeShapes(shapes, boxes)]));
  }

  private groupShapes(slide: string, ids: readonly string[]): string {
    const shapes = this.edit(slide);
    const { xml, root } = shapes;
    const picked = this.topShapes(shapes, ids);
    if (picked.length < 2) throw blocked('Select two or more objects to put them into a group.');
    const boxes = picked.map(({ node }) => {
      if (placeholderOf(node)) throw blocked('A title or another field of the slide layout cannot be in a group.');
      if (tableOf(node)) throw blocked('A table cannot be in a group.');
      if (isSet(shapeLocks(xml, node).noGrp)) throw blocked('This object is locked against grouping in the presentation.');
      const box = node.name === 'mc:AlternateContent' ? undefined : readBox(xml, xfrmOf(node));
      if (!box) throw blocked('FileStudio keeps this object as it is. It cannot be put into a group here.');
      return box;
    });
    if (isAnimated(xml, root, new Set(picked.map((s) => s.id)))) throw blocked('One of these objects has an animation. In a group it would lose it, so FileStudio does not group it.');
    const id = String(shapes.maxId + 1);
    const { x, y, w, h } = boundsOf(boxes);
    const group =
      `<p:grpSp><p:nvGrpSpPr><p:cNvPr id="${id}" name="Group ${shapes.maxId}"/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr><p:grpSpPr><a:xfrm><a:off x="${x}" y="${y}"/><a:ext cx="${w}" cy="${h}"/>` +
      `<a:chOff x="${x}" y="${y}"/><a:chExt cx="${w}" cy="${h}"/></a:xfrm></p:grpSpPr>${picked.map((s) => src(xml, s.node)).join('')}</p:grpSp>`;
    // At the place of the top one, as in PowerPoint.
    this.parts.set(slide, splice(xml, picked.map(({ node }, i) => ({ start: node.start, end: node.end, text: i === picked.length - 1 ? group : '' }))));
    return id;
  }

  private ungroupShapes(slide: string, ids: readonly string[]): string[] {
    const shapes = this.edit(slide);
    const { xml, root, spTree } = shapes;
    const picked = this.topShapes(shapes, ids);
    if (picked.some((s) => s.node.name !== 'p:grpSp')) throw blocked('Only a group can be ungrouped.');
    if (isAnimated(xml, root, new Set(ids))) throw blocked('This group has an animation that would be lost, so FileStudio does not ungroup it.');
    const out: string[] = [];
    const edits = picked.map((group): Splice => {
      const { node } = group;
      if (isSet(shapeLocks(xml, node).noUngrp)) throw blocked('This group is locked in the presentation.');
      const props = kid(node, 'p:grpSpPr');
      if (props?.kids.some((k) => (/^a:effect(?:Lst|Dag)$/.test(k.name) && k.kids.length > 0) || k.name === 'a:scene3d')) throw blocked('This group has an effect (such as a shadow) that would be lost, so FileStudio does not ungroup it.');
      if (group.cNvPr?.kids.some((k) => /^a:hlink/.test(k.name))) throw blocked('This group has a link that would be lost, so FileStudio does not ungroup it.');
      if (node.kids.some((k) => !isDrawable(k) && !['p:nvGrpSpPr', 'p:grpSpPr', 'p:extLst'].includes(k.name))) throw blocked('This group has an object FileStudio keeps as it is. It cannot be ungrouped here.');
      const space = groupSpace(xml, node);
      const fill = props?.kids.find((k) => FILLS.includes(k.name));
      const children = shapes.list.filter((s) => s.parent === group);
      const text = children.map((s) => {
        const own = s.node.name === 'mc:AlternateContent' ? undefined : readBox(xml, xfrmOf(s.node));
        if (!own || !space) throw blocked('This group has an object FileStudio keeps as it is. It cannot be ungrouped here.');
        const box = outOfGroup(space, own);
        if (s.node.name === 'p:graphicFrame' && (box.rot !== 0 || box.flipH || box.flipV)) throw blocked('A chart in this group is turned or mirrored with the group. It cannot be ungrouped here.');
        const same = (Object.keys(box) as Array<keyof Box>).every((k) => (typeof box[k] === 'number' ? Math.round(box[k]) : box[k]) === own[k]);
        const changes = same ? [] : writeBox(xml, s.node, box);
        // "As the group": the fill of the group, now its own.
        for (const n of walkNodes(s.node)) {
          if (n.name !== 'a:grpFill' || !(n.parent === spPrOf(s.node))) continue;
          if (fill && !['a:solidFill', 'a:noFill'].includes(fill.name)) throw blocked('An object of this group shows a part of the fill of the group. It cannot be ungrouped here.');
          changes.push({ start: n.start, end: n.end, text: src(xml, fill) || '<a:noFill/>' });
        }
        const more = lostNamespaces(xml, s.node, xml, spTree);
        if (Object.keys(more).length > 0) changes.push({ start: s.node.start, end: s.node.openEnd, text: withAttrs(xml.slice(s.node.start, s.node.openEnd), more) });
        out.push(s.id);
        return splice(src(xml, s.node), changes.map((c) => ({ start: c.start - s.node.start, end: c.end - s.node.start, text: c.text })));
      });
      return { start: node.start, end: node.end, text: text.join('') };
    });
    this.parts.set(slide, splice(xml, edits));
    this.pruneRels(slide, xml);
    return out;
  }

  private deleteShapes(slide: string, ids: readonly string[]): void {
    const shapes = this.edit(slide);
    const { xml, root } = shapes;
    const picked = this.topShapes(shapes, ids);
    const gone = new Set<string>();
    for (const s of shapes.list) {
      let top: ShapeEntry = s;
      while (top.parent) top = top.parent;
      if (picked.includes(top)) gone.add(s.id);
    }
    const edits: Splice[] = picked.map((s) => ({ start: s.node.start, end: s.node.end, text: '' }));
    // Connectors that were attached to a deleted object stay where they are.
    for (const s of shapes.list) {
      if (gone.has(s.id) || s.node.name !== 'p:cxnSp') continue;
      for (const end of path(s.node, 'p:nvCxnSpPr', 'p:cNvCxnSpPr')?.kids ?? []) {
        if ((end.name === 'a:stCxn' || end.name === 'a:endCxn') && gone.has(attrsAt(xml, end).id ?? '')) edits.push({ start: end.start, end: end.end, text: '' });
      }
    }
    edits.push(...removeAnimations(xml, root, (n) => gone.has(attrsAt(xml, n).spid ?? ''), (spid) => gone.has(spid)));
    this.parts.set(slide, splice(xml, edits));
    this.pruneRels(slide, xml);
  }

  private duplicateShapes(op: Extract<PptxEditOp, { kind: 'shapeDuplicate' }>): Promise<string[]> {
    this.edit(op.slide);
    return this.copyShapes(this.parts, op.slide, op.shapes, op, new Map());
  }

  /** Keeps the objects for 'shapePaste', with the presentation as it is now; refuses what cannot be copied. */
  private copyToClip(slide: string, ids: string[], id: string): { count: number } {
    this.slide(slide);
    const lock = this.slideLock(slide);
    if (lock) throw blocked(lock);
    const parts = new DeckParts(this.parts.zip, this.parts.baseTexts);
    parts.reset(this.parts.over);
    const { xml, idFixes } = this.shapes(slide);
    if (idFixes.length > 0) parts.set(slide, splice(xml, idFixes));
    const shapes = readShapes(parts.text(slide)!, parts.tree(slide));
    const picked = this.topShapes(shapes, ids);
    for (const { node } of picked) if (!canCopy(node)) throw blocked(NOT_COPIED);
    this.clip = { id, parts, slide, shapes: picked.map((s) => s.id), shared: new Map() };
    return { count: picked.length };
  }

  /**
   * Copies objects of the slide `source` to op.slide (ready for a change). `from`: the package they are read from, this one or an
   * earlier state of it. `shared`: pictures of the earlier state that were put back already.
   */
  private async copyShapes(from: DeckParts, source: string, shapeIds: readonly string[], op: { slide: string; dx: number; dy: number }, shared: Map<string, string>): Promise<string[]> {
    const own = from === this.parts;
    const target = this.shapes(op.slide);
    const shapes = own ? target : readShapes(from.text(source)!, from.tree(source));
    const { xml } = shapes;
    const picked = this.topShapes(shapes, shapeIds);
    let nextId = target.maxId;
    const ids = new Map<string, string>();
    const newId = (old: string): string => {
      let id = ids.get(old);
      if (!id) ids.set(old, (id = String(++nextId)));
      return id;
    };
    const all = picked.map((s) => [...walkNodes(s.node)]);
    for (const node of all.flat()) if (node.name.endsWith(':cNvPr') && attrsAt(xml, node).id !== '0') newId(attrsAt(xml, node).id ?? '');
    const rels = from.rels(source);
    // A placeholder stays one on a slide with the same layout where its place is free.
    const phKey = (text: string, node: XNode): string => {
      const { type = 'obj', idx = '' } = attrsAt(text, placeholderOf(node));
      return `${/^(?:title|ctrTitle)$/.test(type) ? 'title' : type} ${idx}`;
    };
    const sameLayout = from.relTarget(source, 'slideLayout') === this.parts.relTarget(op.slide, 'slideLayout');
    const taken = new Set(target.list.filter((s) => placeholderOf(s.node)).map((s) => phKey(target.xml, s.node)));
    const copiedRels = new Map<string, string | null>();
    const copies: string[] = [];
    const result: string[] = [];
    for (const [i, s] of picked.entries()) {
      if (!canCopy(s.node)) throw blocked(NOT_COPIED);
      const raw = src(xml, s.node);
      const edits: Splice[] = [];
      const put = (node: XNode, set: Record<string, string | null>): void => {
        edits.push({ start: node.start - s.node.start, end: node.openEnd - s.node.start, text: withAttrs(xml.slice(node.start, node.openEnd), set) });
      };
      for (const node of all[i]) {
        const a = attrsAt(xml, node);
        const set: Record<string, string | null> = {};
        if (node.name.endsWith(':cNvPr') && a.id !== '0') set.id = newId(a.id ?? '');
        if (node.name === 'a:stCxn' || node.name === 'a:endCxn') {
          if (ids.has(a.id)) set.id = ids.get(a.id)!;
          else if (!own) {
            // The object this end was attached to was not copied: the line keeps its place.
            edits.push({ start: node.start - s.node.start, end: node.end - s.node.start, text: '' });
            continue;
          }
        }
        if (node.name.endsWith(':creationId') && /^\{[0-9A-F-]{36}\}$/i.test(a.id ?? '')) {
          set.id = otherGuid(a.id, own ? String(nextId + i) : `${op.slide} ${nextId + i}`);
          // The number of a deleted copy is used again: another copy can have this one already.
          while (target.xml.includes(set.id)) set.id = otherGuid(set.id, 'again');
        }
        if (node === s.node && !own) Object.assign(set, lostNamespaces(xml, node, target.xml, target.spTree));
        for (const [name, value] of Object.entries(a)) {
          const rel = /^\w+:/.test(name) && !name.startsWith('xmlns:') ? rels.find((r) => r.id === value) : undefined;
          if (!rel) {
            if (!own && name.startsWith('r:') && value) throw blocked('This object leads to a part that is not in the presentation. It cannot be copied.');
            continue;
          }
          const isShared = rel.external || SHARED_RELS.has(rel.type);
          if (own && (isShared || !from.has(rel.target))) continue;
          // A chart gets its own copy.
          const key = isShared ? value : `${i} ${value}`;
          let rid = copiedRels.get(key);
          if (rid === undefined) {
            const type = attrsOf(from.text(relsOf(source))!.match(new RegExp(`<[^<>]*\\sId=["']${regexText(value)}["'][^<>]*>`))?.[0] ?? '').Type ?? rel.type;
            if (rel.external) rid = this.parts.addRel(op.slide, type, rel.target, true);
            else if (rel.type === 'slide' && !this.parts.has(rel.target)) rid = null;
            else if (!from.has(rel.target)) throw blocked('This object leads to a part that is not in the presentation. It cannot be copied.');
            else if (!isShared) rid = this.parts.addRel(op.slide, type, await this.parts.copyPart(from.realName(rel.target), new Map(), from));
            else {
              const part = rel.type === 'slide' ? this.parts.realName(rel.target) : await this.parts.sharePart(rel.target, from, shared);
              const there = this.parts.rels(op.slide).find((r) => !r.external && r.type === rel.type && r.target.toLowerCase() === part.toLowerCase());
              rid = there?.id ?? this.parts.addRel(op.slide, type, part);
            }
            copiedRels.set(key, rid);
          }
          if (rid === null) {
            // A link to a slide that was deleted since then.
            if (!/^a:hlink/.test(node.name)) throw blocked(NOT_COPIED);
            Object.assign(set, { [name]: '', action: 'ppaction://noaction' });
          } else set[name] = rid;
        }
        if (Object.keys(set).length > 0) put(node, set);
      }
      let copy = splice(raw, edits);
      let node = parseXmlTree(copy);
      const box = this.boxOf(source, copy, node, from);
      if (placeholderOf(node) && source !== op.slide) {
        const key = phKey(copy, node);
        if (!sameLayout || taken.has(key)) {
          copy = this.withoutPlaceholder(from, source, s, xml, copy);
          node = parseXmlTree(copy);
        }
        taken.add(key);
      }
      const at = box && { ...box, x: box.x + Math.round(op.dx * EMU_PER_PT), y: box.y + Math.round(op.dy * EMU_PER_PT) };
      copies.push(at ? splice(copy, writeBox(copy, node, at)) : copy);
      result.push(newId(attrsAt(xml, s.cNvPr).id ?? ''));
    }
    this.parts.set(op.slide, splice(target.xml, [insertInto(target.xml, target.spTree, copies.join(''), kid(target.spTree, 'p:extLst'))]));
    return result;
  }

  /**
   * A copied placeholder (`copy`) as an object of its own that looks the same: what it takes from the layout and master of its
   * slide is written into it. (Its place is written by the caller.)
   */
  private withoutPlaceholder(from: DeckParts, slide: string, shape: ShapeEntry, xml: string, copy: string): string {
    const node = parseXmlTree(copy);
    const ph = placeholderOf(node)!;
    const edits: Splice[] = [{ start: ph.start, end: ph.end, text: '' }];
    for (const n of walkNodes(kid(node, NV_NAMES[node.name])!)) {
      if (LOCK_NAMES.includes(n.name)) edits.push({ start: n.start, end: n.openEnd, text: withAttrs(copy.slice(n.start, n.openEnd), { noGrp: null }) });
    }
    const spPr = kid(node, 'p:spPr');
    if (spPr) {
      const bases = this.placeholderBases(slide, xml, shape.node, from);
      const look = new XEl(src(copy, spPr));
      const groups = node.name === 'p:sp' ? [...SPPR_GROUPS, FILLS] : SPPR_GROUPS;
      for (const base of bases) inheritInto(look, src(base.xml, kid(base.node, 'p:spPr')) || '<p:spPr/>', groups, SPPR_ORDER);
      if (!look.get('a:custGeom', 'a:prstGeom')) look.add('<a:prstGeom prst="rect"><a:avLst/></a:prstGeom>', SPPR_ORDER);
      edits.push({ start: spPr.start, end: spPr.end, text: look.toString() });
      const body = kid(node, 'p:txBody');
      const bodyPr = kid(body, 'a:bodyPr');
      const oldBody = kid(shape.node, 'p:txBody');
      if (body && bodyPr && oldBody) {
        const box = new XEl(src(copy, bodyPr));
        for (const base of bases) inheritInto(box, src(base.xml, path(base.node, 'p:txBody', 'a:bodyPr')) || '<a:bodyPr/>', BODYPR_GROUPS, BODYPR_ORDER);
        const { chain } = this.textContext({ slide, shape: shape.id }, shape, xml, oldBody, from);
        const levels = Array.from({ length: 9 }, (_v, lvl) => chain(lvl)).map((list) => (list.length > 0 ? mergedLevel(list) : '')).join('');
        const styles = `<a:lstStyle>${levels}</a:lstStyle>`;
        const old = kid(body, 'a:lstStyle');
        edits.push({ start: bodyPr.start, end: bodyPr.end, text: box.toString() + (old ? '' : styles) });
        if (old) edits.push({ start: old.start, end: old.end, text: styles });
      }
      const own = new Set([...copy.matchAll(/\sr:\w+="([^"]+)"/g)].map((m) => m[1]));
      if (edits.some((e) => [...e.text.matchAll(/\sr:\w+="([^"]+)"/g)].some((m) => !own.has(m[1])))) throw blocked('This object takes a picture from its slide layout. It cannot be copied to this slide.');
    }
    return splice(copy, edits);
  }

  private orderShapes(op: Extract<PptxEditOp, { kind: 'shapeOrder' }>): void {
    const shapes = this.edit(op.slide);
    const { xml } = shapes;
    const picked = new Set(this.topShapes(shapes, op.shapes));
    const slots = shapes.list.filter((s) => !s.parent);
    let order = slots.slice();
    if (op.to === 'front') order = [...slots.filter((s) => !picked.has(s)), ...slots.filter((s) => picked.has(s))];
    else if (op.to === 'back') order = [...slots.filter((s) => picked.has(s)), ...slots.filter((s) => !picked.has(s))];
    else {
      const up = op.to === 'forward';
      const seq = up ? [...order.keys()].reverse() : [...order.keys()];
      const step = up ? 1 : -1;
      for (const i of seq) {
        const other = order[i + step];
        if (picked.has(order[i]) && other && !picked.has(other)) [order[i], order[i + step]] = [other, order[i]];
      }
    }
    const edits = slots.flatMap((slot, i) => (order[i] === slot ? [] : [{ start: slot.node.start, end: slot.node.end, text: src(xml, order[i].node) }]));
    if (edits.length > 0) this.parts.set(op.slide, splice(xml, edits));
  }

  private styleShapes(op: Extract<PptxEditOp, { kind: 'shapeStyle' }>): void {
    const shapes = this.edit(op.slide);
    const { xml } = shapes;
    const edits: Splice[] = [];
    for (const id of op.shapes) {
      const { node } = this.shape(shapes, id);
      const spPr = kid(node, 'p:spPr');
      if (!spPr || isMedia(node) || !['p:sp', 'p:cxnSp', 'p:pic'].includes(node.name)) throw blocked('This object has no fill or line that can be changed here.');
      const el = new XEl(src(xml, spPr));
      if (op.fill !== undefined) {
        if (node.name !== 'p:sp') throw blocked('A line or picture has no fill.');
        const old = transparencyOf(el.get('a:solidFill', 'a:gradFill')) ?? 0;
        el.remove(...FILLS);
        if (op.fill !== null) el.add(op.fill === 'none' ? '<a:noFill/>' : withTransparency(solidFill(op.fill), old), SPPR_ORDER);
      }
      if (op.transparency !== undefined) {
        const blip = path(node, 'p:blipFill', 'a:blip');
        if (blip) {
          const picture = new XEl(src(xml, blip)).remove('a:alphaModFix');
          if (op.transparency > 0) picture.kids.unshift({ name: 'a:alphaModFix', xml: `<a:alphaModFix amt="${Math.round((100 - op.transparency) * 1000)}"/>` });
          edits.push({ start: blip.start, end: blip.end, text: picture.toString() });
        } else if (node.name !== 'p:sp') throw blocked('A line has no fill. Change the transparency of the line instead.');
        else {
          const fill = this.themeFill(xml, node, el, 'a:fillRef');
          el.remove(...FILLS).add(withTransparency(fill, op.transparency), SPPR_ORDER);
        }
      }
      if (op.shadow !== undefined) {
        if (el.get('a:effectDag')) throw blocked('This object has an effect that FileStudio cannot change.');
        const effects = new XEl(el.get('a:effectLst') ?? '<a:effectLst/>').remove(...SHADOW_KINDS);
        if (op.shadow !== 'none') effects.add(shadowXml(op.shadow), EFFECT_ORDER);
        el.remove('a:effectLst').add(effects.toString(), SPPR_ORDER);
      }
      if ((op.startEnd !== undefined || op.tailEnd !== undefined) && !isLine(xml, node)) throw blocked('Only a line can have arrow heads.');
      if ([op.line, op.lineWidth, op.dash, op.startEnd, op.tailEnd, op.lineTransparency].some((v) => v !== undefined)) {
        const ln = new XEl(el.get('a:ln') ?? '<a:ln/>');
        if (op.lineWidth !== undefined) ln.attrs({ w: Math.round(op.lineWidth * EMU_PER_PT) });
        if (op.line !== undefined) {
          const old = transparencyOf(ln.get('a:solidFill', 'a:gradFill')) ?? 0;
          ln.remove(...FILLS);
          if (op.line !== null) ln.add(op.line === 'none' ? '<a:noFill/>' : withTransparency(solidFill(op.line), old), LN_ORDER);
        }
        if (op.dash !== undefined) ln.remove('a:prstDash', 'a:custDash').add(`<a:prstDash val="${op.dash}"/>`, LN_ORDER);
        for (const [name, type] of [['a:headEnd', op.startEnd], ['a:tailEnd', op.tailEnd]] as const) {
          if (type === undefined) continue;
          const end = new XEl(ln.get(name) ?? `<${name}/>`).attrs({ type });
          ln.remove(name).add(end.toString(), LN_ORDER);
        }
        if (op.lineTransparency !== undefined) ln.add(withTransparency(this.themeFill(xml, node, ln, 'a:lnRef', true), op.lineTransparency), LN_ORDER);
        el.remove('a:ln');
        const text = ln.toString();
        if (text !== '<a:ln/>') el.add(text, SPPR_ORDER);
      }
      edits.push({ start: spPr.start, end: spPr.end, text: el.toString() });
    }
    this.parts.set(op.slide, splice(xml, edits));
    this.pruneRels(op.slide, xml);
  }

  /** The own colour of a fill or line, else the one its theme style gives it, ready to be written into the object. `take`: out of `el`. */
  private themeFill(xml: string, node: XNode, el: XEl, ref: 'a:fillRef' | 'a:lnRef', take = false): string {
    const what = ref === 'a:lnRef' ? 'line' : 'fill';
    const own = el.get('a:solidFill', 'a:gradFill');
    if (take) el.remove('a:solidFill', 'a:gradFill');
    if (own) return own;
    if (el.get('a:noFill')) throw blocked(`This object has no ${what}. Choose a colour first.`);
    const style = path(node, 'p:style', ref);
    const color = style?.kids.find((k) => /^a:\w+Clr$/.test(k.name));
    const index = Number(attrsAt(xml, style).idx);
    // The first fill of a theme is its plain colour; the others are gradients.
    if (el.get(...FILLS) || !color || !(ref === 'a:lnRef' ? index > 0 : index === 1)) throw blocked(`The ${what} of this object comes from the theme or is a picture or pattern. Choose a colour first.`);
    return `<a:solidFill>${src(xml, color)}</a:solidFill>`;
  }

  private addPicture(slide: string, data: Uint8Array): { rid: string; width: number; height: number } {
    const info = readPicture(data);
    const part = this.parts.freshName('ppt/media/image1.png', `.${info.ext}`);
    this.parts.add(part, new Uint8Array(data), info.type);
    return { rid: this.parts.addRel(slide, 'image', part), width: info.width, height: info.height };
  }

  private insertPicture(op: Extract<PptxEditOp, { kind: 'pictureInsert' }>): string {
    const { spTree, maxId, xml } = this.edit(op.slide);
    if (op.w <= 0 || op.h <= 0) throw invalid('size');
    const id = maxId + 1;
    const { rid } = this.addPicture(op.slide, op.data);
    const emu = (v: number): number => Math.round(v * EMU_PER_PT);
    const pic =
      `<p:pic><p:nvPicPr>${withAttrs('<p:cNvPr/>', { id, name: `Picture ${id - 1}`, descr: op.alt || undefined })}<p:cNvPicPr><a:picLocks noChangeAspect="1"/></p:cNvPicPr><p:nvPr/></p:nvPicPr>` +
      `<p:blipFill><a:blip r:embed="${rid}"/><a:stretch><a:fillRect/></a:stretch></p:blipFill>` +
      `<p:spPr><a:xfrm><a:off x="${emu(op.x)}" y="${emu(op.y)}"/><a:ext cx="${emu(op.w)}" cy="${emu(op.h)}"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></p:spPr></p:pic>`;
    this.parts.set(op.slide, splice(xml, [insertInto(xml, spTree, pic, kid(spTree, 'p:extLst'))]));
    return String(id);
  }

  private replacePicture(slide: string, id: string, data: Uint8Array): void {
    const shapes = this.edit(slide);
    const { xml } = shapes;
    const { node } = this.shape(shapes, id);
    const fill = kid(node, 'p:blipFill');
    const blip = kid(fill, 'a:blip');
    if (node.name !== 'p:pic' || !fill || !blip || isMedia(node)) throw blocked('This object is not a picture that can be replaced.');
    const { rid, width, height } = this.addPicture(slide, data);
    // Effects and the SVG version in the extension list belong to the old picture, and so does the crop.
    const el = new XEl(src(xml, blip)).remove('a:extLst').attrs({ 'r:embed': rid, 'r:link': null });
    const edits: Splice[] = [{ start: blip.start, end: blip.end, text: el.toString() }];
    const crop = kid(fill, 'a:srcRect');
    if (crop) edits.push({ start: crop.start, end: crop.end, text: '' });
    const box = this.boxOf(slide, xml, node);
    if (box && box.w > 0 && box.h > 0) {
      const scale = Math.min(box.w / width, box.h / height);
      const [w, h] = [Math.max(1, Math.round(width * scale)), Math.max(1, Math.round(height * scale))];
      if (Math.abs(w - box.w) > 1 || Math.abs(h - box.h) > 1) edits.push(...writeBox(xml, node, { ...box, x: box.x + (box.w - w) / 2, y: box.y + (box.h - h) / 2, w, h }));
    }
    this.parts.set(slide, splice(xml, edits));
    this.followLines(slide, shapes, new Map());
    this.pruneRels(slide, xml);
  }

  private cropPicture(op: Extract<PptxEditOp, { kind: 'pictureCrop' }>): void {
    const shapes = this.edit(op.slide);
    const { xml } = shapes;
    const shape = this.shape(shapes, op.shape);
    const { node } = shape;
    const old = node.name === 'p:pic' ? cropOf(xml, node) : undefined;
    const box = this.boxOf(op.slide, xml, node);
    if (!old || !box || box.w <= 0 || box.h <= 0) throw blocked('This object is not a picture that can be cropped.');
    const crop: PptxCrop = op.crop ? { ...old, ...op.crop } : { l: 0, t: 0, r: 0, b: 0 };
    if (crop.l + crop.r > 1 - MIN_CROP + 1e-9 || crop.t + crop.b > 1 - MIN_CROP + 1e-9) throw blocked('Nothing of the picture would be left.');
    // The whole picture in the size it is shown in; what is seen of it stays where it is.
    const [w, h] = [box.w / (1 - old.l - old.r), box.h / (1 - old.t - old.b)];
    const next = { ...box, w: Math.max(1, w * (1 - crop.l - crop.r)), h: Math.max(1, h * (1 - crop.t - crop.b)) };
    const [dx, dy] = rotated(((crop.l - old.l - (crop.r - old.r)) / 2) * w * (box.flipH ? -1 : 1), ((crop.t - old.t - (crop.b - old.b)) / 2) * h * (box.flipV ? -1 : 1), box.rot);
    next.x = box.x + box.w / 2 + dx - next.w / 2;
    next.y = box.y + box.h / 2 + dy - next.h / 2;
    const part = (v: number): number | null => Math.round(v * 100000) || null;
    const sides = { l: part(crop.l), t: part(crop.t), r: part(crop.r), b: part(crop.b) };
    const was = { l: part(old.l), t: part(old.t), r: part(old.r), b: part(old.b) };
    if ((['l', 't', 'r', 'b'] as const).every((k) => sides[k] === was[k])) return;
    const fill = kid(node, 'p:blipFill')!;
    const rect = kid(fill, 'a:srcRect');
    const text = Object.values(sides).some((v) => v !== null) ? withAttrs('<a:srcRect/>', sides) : '';
    const edit = rect ? { start: rect.start, end: rect.end, text } : { start: kid(fill, 'a:blip')!.end, end: kid(fill, 'a:blip')!.end, text };
    this.parts.set(op.slide, splice(xml, [edit, ...placeShapes(shapes, new Map([[shape, next]]))]));
    this.followLines(op.slide, shapes, new Map());
  }

  private anchorText(op: Extract<PptxEditOp, { kind: 'textAnchor' }>): void {
    const shapes = this.edit(op.slide);
    const { xml } = shapes;
    const anchor = ANCHORS[op.anchor];
    const edits = op.shapes.map((id): Splice => {
      const { node } = this.shape(shapes, id);
      if (node.name !== 'p:sp') throw blocked('This object has no text whose place can be changed.');
      const body = kid(node, 'p:txBody');
      if (!body) return insertInto(xml, node, EMPTY_SHAPE_TEXT.replace('anchor="ctr"', `anchor="${anchor}"`), kid(node, 'p:extLst'));
      const bodyPr = kid(body, 'a:bodyPr');
      if (!bodyPr) return insertInto(xml, body, `<a:bodyPr anchor="${anchor}"/>`, body.kids[0]);
      return { start: bodyPr.start, end: bodyPr.openEnd, text: withAttrs(xml.slice(bodyPr.start, bodyPr.openEnd), { anchor }) };
    });
    this.parts.set(op.slide, splice(xml, edits));
  }

  // ----- tables -----

  private createTable(op: Extract<PptxEditOp, { kind: 'tableCreate' }>): string {
    const { xml, spTree, maxId } = this.edit(op.slide);
    this.needTableStyle();
    const id = maxId + 1;
    const emu = (v: number): number => Math.round(v * EMU_PER_PT);
    const [w, h] = [Math.max(1, Math.round(emu(op.w) / op.columns)), Math.max(1, Math.round(emu(op.h) / op.rows))];
    const cell = '<a:tc><a:txBody><a:bodyPr/><a:lstStyle/><a:p/></a:txBody><a:tcPr/></a:tc>';
    const frame =
      `<p:graphicFrame><p:nvGraphicFramePr><p:cNvPr id="${id}" name="Table ${id - 1}"/><p:cNvGraphicFramePr><a:graphicFrameLocks noGrp="1"/></p:cNvGraphicFramePr><p:nvPr/></p:nvGraphicFramePr>` +
      `<p:xfrm><a:off x="${emu(op.x)}" y="${emu(op.y)}"/><a:ext cx="${w * op.columns}" cy="${h * op.rows}"/></p:xfrm>` +
      `<a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/table"><a:tbl><a:tblPr firstRow="1" bandRow="1"><a:tableStyleId>${TABLE_STYLE_ID}</a:tableStyleId></a:tblPr>` +
      `<a:tblGrid>${`<a:gridCol w="${w}"/>`.repeat(op.columns)}</a:tblGrid>${`<a:tr h="${h}">${cell.repeat(op.columns)}</a:tr>`.repeat(op.rows)}</a:tbl></a:graphicData></a:graphic></p:graphicFrame>`;
    this.parts.set(op.slide, splice(xml, [insertInto(xml, spTree, frame, kid(spTree, 'p:extLst'))]));
    return String(id);
  }

  /** The part with the table styles; made when there is none. */
  private tableStyles(): string {
    const part = this.parts.relTarget(PRESENTATION, 'tableStyles');
    if (part) return part;
    const usual = 'ppt/tableStyles.xml';
    const made = this.parts.has(usual) ? this.parts.freshName(usual) : usual;
    this.parts.add(made, `${XML_HEAD}<a:tblStyleLst xmlns:a="${PML_NAMESPACES.a}" def="${TABLE_STYLE_ID}"></a:tblStyleLst>`, `${PML_TYPE}tableStyles+xml`);
    this.parts.addRel(PRESENTATION, 'tableStyles', made);
    return made;
  }

  /** The style of new tables: PowerPoint knows it by its id, but the file should say how it looks for every other program. */
  private needTableStyle(): void {
    const part = this.tableStyles();
    const xml = this.text(part);
    const root = this.parts.tree(part);
    if (root.name !== 'a:tblStyleLst' || root.kids.some((k) => attrsAt(xml, k).styleId?.toUpperCase() === TABLE_STYLE_ID)) return;
    this.parts.set(part, splice(xml, [insertInto(xml, root, tableStyleXml())]));
  }

  /** A table whose rows all have as many cells as it has columns. */
  private regularTable(slide: string, id: string): { shapes: SlideShapes; xml: string; node: XNode; grid: XNode; rows: XNode[]; cols: XNode[]; cells: XNode[][] } {
    const shapes = this.edit(slide);
    const { node } = this.shape(shapes, id);
    const table = tableOf(node);
    const grid = kid(table, 'a:tblGrid');
    if (!table || !grid) throw blocked('This object is not a table.');
    const rows = table.kids.filter((k) => k.name === 'a:tr');
    const cols = grid.kids.filter((k) => k.name === 'a:gridCol');
    const cells = rows.map((r) => r.kids.filter((k) => k.name === 'a:tc'));
    if (cells.some((r) => r.length !== cols.length)) throw blocked('This table is not regular. FileStudio does not change its cells.');
    return { shapes, xml: shapes.xml, node, grid, rows, cols, cells };
  }

  /** The range with every merged cell it touches as a whole. */
  private wholeCells(xml: string, cells: readonly XNode[][], range: PptxCellRange): PptxCellRange {
    let [r1, c1, r2, c2] = range;
    if (r2 >= cells.length || c2 >= cells[0].length) throw blocked('This table cell does not exist any more. Nothing was changed.');
    for (let grown = true; grown; ) {
      grown = false;
      cells.forEach((row, r) => row.forEach((c, col) => {
        const a = attrsAt(xml, c);
        const [rows, columns] = [Number(a.rowSpan) || 1, Number(a.gridSpan) || 1];
        if ((rows < 2 && columns < 2) || isSet(a.hMerge) || isSet(a.vMerge)) return;
        const [rEnd, cEnd] = [Math.min(cells.length, r + rows) - 1, Math.min(row.length, col + columns) - 1];
        if (r > r2 || rEnd < r1 || col > c2 || cEnd < c1 || (r >= r1 && rEnd <= r2 && col >= c1 && cEnd <= c2)) return;
        [r1, c1, r2, c2] = [Math.min(r1, r), Math.min(c1, col), Math.max(r2, rEnd), Math.max(c2, cEnd)];
        grown = true;
      }));
    }
    return [r1, c1, r2, c2];
  }

  private mergeCells(op: Extract<PptxEditOp, { kind: 'tableMerge' }>): void {
    const { xml, cells } = this.regularTable(op.slide, op.shape);
    const [r1, c1, r2, c2] = this.wholeCells(xml, cells, op.range);
    if (r1 === r2 && c1 === c2) throw blocked('Select two or more cells to merge them.');
    const [rows, columns] = [r2 - r1 + 1, c2 - c1 + 1];
    const first = attrsAt(xml, cells[r1][c1]);
    if (isSet(first.hMerge) || isSet(first.vMerge)) throw blocked('This table is not regular. FileStudio does not change its cells.');
    if ((Number(first.rowSpan) || 1) === rows && (Number(first.gridSpan) || 1) === columns) return; // it is one cell already
    const paragraphs: string[] = [];
    const edits: Splice[] = [];
    for (let r = r1; r <= r2; r++) {
      for (let c = c1; c <= c2; c++) {
        const cell = cells[r][c];
        const a = attrsAt(xml, cell);
        const open = withAttrs(`${openTagBody(xml.slice(cell.start, cell.openEnd))}>`, {
          rowSpan: r === r1 && rows > 1 ? rows : null,
          gridSpan: c === c1 && columns > 1 ? columns : null,
          hMerge: c > c1 ? 1 : null,
          vMerge: r > r1 ? 1 : null,
        });
        // (Text that was hidden under a merged cell before stays there.)
        const covered = isSet(a.hMerge) || isSet(a.vMerge);
        const body = kid(cell, 'a:txBody');
        const nodes = covered ? [] : (body?.kids.filter((k) => k.name === 'a:p') ?? []);
        const hasText = nodes.some((p) => readPara(xml, p).pieces.length > 0);
        if (hasText) paragraphs.push(...nodes.map((p) => src(xml, p)));
        if (r === r1 && c === c1) continue;
        const inner = xml.slice(cell.openEnd, cell.closeStart);
        edits.push({ start: cell.start, end: cell.end, text: hasText ? this.emptyCell(xml, cell, open) : `${open}${inner}</a:tc>` });
      }
    }
    const top = cells[r1][c1];
    const body = kid(top, 'a:txBody');
    const text = body && paragraphs.length === 0
      ? src(xml, body)
      : `<a:txBody>${src(xml, kid(body, 'a:bodyPr')) || '<a:bodyPr/>'}${src(xml, kid(body, 'a:lstStyle'))}${paragraphs.join('') || '<a:p/>'}</a:txBody>`;
    // Its right and lower edges are the ones of the last cells.
    const props = new XEl(src(xml, kid(top, 'a:tcPr')) || '<a:tcPr/>');
    for (const [name, last] of [['a:lnR', cells[r1][c2]], ['a:lnB', cells[r2][c1]]] as const) {
      const line = src(xml, path(last, 'a:tcPr', name));
      if (line) props.remove(name).add(line, TCPR_ORDER);
    }
    const open = withAttrs(`${openTagBody(xml.slice(top.start, top.openEnd))}>`, { rowSpan: rows > 1 ? rows : null, gridSpan: columns > 1 ? columns : null });
    edits.push({ start: top.start, end: top.end, text: `${open}${text}${props}${src(xml, kid(top, 'a:extLst'))}</a:tc>` });
    this.parts.set(op.slide, splice(xml, edits));
    this.pruneRels(op.slide, xml);
  }

  private splitCell(op: Extract<PptxEditOp, { kind: 'tableSplit' }>): void {
    const { xml, rows, cols, cells } = this.regularTable(op.slide, op.shape);
    const [r, c] = op.cell;
    const cell = cells[r]?.[c];
    if (!cell) throw blocked('This table cell does not exist any more. Nothing was changed.');
    const a = attrsAt(xml, cell);
    if (isSet(a.hMerge) || isSet(a.vMerge)) throw blocked('This cell is covered by a merged cell. Split the merged cell instead.');
    const tag = (n: XNode, set: Record<string, string | number | null>): Splice => ({ start: n.start, end: n.openEnd, text: withAttrs(xml.slice(n.start, n.openEnd), set) });
    const [height, width] = [Number(a.rowSpan) || 1, Number(a.gridSpan) || 1];
    const edits: Splice[] = [];
    if (height > 1 || width > 1) {
      for (const row of cells.slice(r, r + height)) for (const n of row.slice(c, c + width)) edits.push(tag(n, { rowSpan: null, gridSpan: null, hMerge: null, vMerge: null }));
      this.parts.set(op.slide, splice(xml, edits));
      return;
    }
    // One more column (row); the cells of the other rows (columns) become merged cells over both.
    const byRow = op.into === 'rows';
    const line = byRow ? rows[r] : cols[c];
    const sizeAttr = byRow ? 'h' : 'w';
    const size = Number(attrsAt(xml, line)[sizeAttr]) || 0;
    if (size < 2) throw blocked('This cell is too small to be split.');
    const [cover, span, otherCover, otherSpan] = byRow ? ['vMerge', 'rowSpan', 'hMerge', 'gridSpan'] : ['hMerge', 'gridSpan', 'vMerge', 'rowSpan'];
    const second = (own: XNode, other: number): string => {
      if (own === cell) return this.emptyCell(xml, cell, withAttrs(`${openTagBody(xml.slice(cell.start, cell.openEnd))}>`, { id: null }));
      let at = byRow ? r : c;
      const origin = (): XNode => (byRow ? cells[at][other] : cells[other][at]);
      while (at > 0 && isSet(attrsAt(xml, origin())[cover])) at--;
      const first = origin();
      const b = attrsAt(xml, first);
      edits.push(tag(first, { [span]: (Number(b[span]) || 1) + 1 }));
      return this.emptyCell(xml, own, withAttrs('<a:tc>', { [cover]: 1, [otherCover]: isSet(b[otherCover]) ? 1 : null, [otherSpan]: Number(b[otherSpan]) > 1 ? b[otherSpan] : null }));
    };
    if (byRow) {
      const inner = cells[r].map((n, i) => second(n, i)).join('');
      edits.push(tag(line, { h: Math.ceil(size / 2) }));
      edits.push({ start: line.end, end: line.end, text: `${withAttrs(xml.slice(line.start, line.openEnd), { h: Math.floor(size / 2) })}${inner}${this.freshTableIds(xml, src(xml, kid(line, 'a:extLst')))}</a:tr>` });
    } else {
      const column = src(xml, line);
      edits.push(tag(line, { w: Math.ceil(size / 2) }));
      edits.push({ start: line.end, end: line.end, text: this.freshTableIds(xml, withAttrs(xml.slice(line.start, line.openEnd), { w: Math.floor(size / 2) }) + column.slice(line.openEnd - line.start)) });
      cells.forEach((row, i) => edits.push({ start: row[c].end, end: row[c].end, text: second(row[c], i) }));
    }
    this.parts.set(op.slide, splice(xml, edits));
  }

  private styleCells(op: Extract<PptxEditOp, { kind: 'cellStyle' }>): void {
    const { xml, cells } = this.regularTable(op.slide, op.shape);
    const [r1, c1, r2, c2] = this.wholeCells(xml, cells, op.range);
    const edits: Splice[] = [];
    for (const cell of cells.slice(r1, r2 + 1).flatMap((row) => row.slice(c1, c2 + 1))) {
      const old = kid(cell, 'a:tcPr');
      const el = new XEl(src(xml, old) || '<a:tcPr/>');
      if (op.fill !== undefined) {
        el.remove(...FILLS);
        if (op.fill !== null) el.add(op.fill === 'none' ? '<a:noFill/>' : solidFill(op.fill), TCPR_ORDER);
      }
      if (op.anchor !== undefined) el.attrs({ anchor: ANCHORS[op.anchor] });
      edits.push(old ? { start: old.start, end: old.end, text: el.toString() } : insertInto(xml, cell, el.toString(), kid(cell, 'a:extLst')));
    }
    this.parts.set(op.slide, splice(xml, edits));
    this.pruneRels(op.slide, xml);
  }

  /** A cell without text that looks like `c`. */
  private emptyCell(xml: string, c: XNode, open: string): string {
    const body = kid(c, 'a:txBody');
    const first = kid(body, 'a:p');
    const p = first ? readPara(xml, first) : { open: '<a:p>', pPr: '', pieces: [], end: '', text: '' };
    const end = p.end || asEnd(p.pieces.find((x) => x.type === 'text')?.rPr ?? '');
    const text = `<a:txBody>${src(xml, kid(body, 'a:bodyPr')) || '<a:bodyPr/>'}${src(xml, kid(body, 'a:lstStyle'))}${paraXml({ open: '<a:p>', pPr: p.pPr, pieces: [], end })}</a:txBody>`;
    return `${open}${text}${src(xml, kid(c, 'a:tcPr'))}</a:tc>`;
  }

  private editTable(op: Extract<PptxEditOp, { kind: 'tableInsert' | 'tableDelete' }>): void {
    const shapes = this.edit(op.slide);
    const { xml } = shapes;
    const { node } = this.shape(shapes, op.shape);
    const table = tableOf(node);
    const grid = kid(table, 'a:tblGrid');
    if (!table || !grid) throw blocked('This object is not a table.');
    const rows = table.kids.filter((k) => k.name === 'a:tr');
    const cols = grid.kids.filter((k) => k.name === 'a:gridCol');
    const cells = rows.map((r) => r.kids.filter((k) => k.name === 'a:tc'));
    if (cells.some((r) => r.length !== cols.length)) throw blocked('This table is not regular. FileStudio does not change its rows and columns.');
    const row = op.what === 'row';
    const lines = row ? rows : cols;
    const lineCells = (i: number): XNode[] => (row ? cells[i] : cells.map((r) => r[i]));
    // A merged area that crosses the place would be torn apart.
    const [cover, span] = row ? ['vMerge', 'rowSpan'] : ['hMerge', 'gridSpan'];
    const merged = 'This place is inside merged cells. FileStudio does not change it.';
    const edits: Splice[] = [];
    let grown: number;
    if (op.kind === 'tableInsert') {
      if (op.at > lines.length || lines.length === 0) throw invalid('at');
      if (op.at < lines.length && lineCells(op.at).some((c) => isSet(attrsAt(xml, c)[cover]))) throw blocked(merged);
      const model = op.at > 0 ? op.at - 1 : 0;
      const emptyCell = (c: XNode): string => this.emptyCell(xml, c, withAttrs(`${openTagBody(xml.slice(c.start, c.openEnd))}>`, { [cover]: null, [span]: null, id: null }));
      const line = lines[model];
      const own = (raw: string): string => this.freshTableIds(xml, raw);
      const at = (list: XNode[], owner: XNode): number => (op.at < list.length ? list[op.at].start : (list[list.length - 1]?.end ?? owner.openEnd));
      if (row) {
        const ext = kid(line, 'a:extLst');
        const text = `${xml.slice(line.start, line.openEnd)}${lineCells(model).map(emptyCell).join('')}${own(src(xml, ext))}</a:tr>`;
        edits.push({ start: at(rows, table), end: at(rows, table), text });
        grown = Number(attrsAt(xml, line).h) || 0;
      } else {
        edits.push({ start: at(cols, grid), end: at(cols, grid), text: own(src(xml, line)) });
        cells.forEach((r, i) => edits.push({ start: at(r, rows[i]), end: at(r, rows[i]), text: emptyCell(r[model]) }));
        grown = Number(attrsAt(xml, line).w) || 0;
      }
    } else {
      const end = op.at + op.count;
      if (end > lines.length) throw invalid('at');
      if (op.count === lines.length) throw blocked('A table needs at least one row and one column. Delete the table instead.');
      for (let i = op.at; i < end; i++) {
        for (const c of lineCells(i)) if (isSet(attrsAt(xml, c)[cover]) || Number(attrsAt(xml, c)[span]) > 1) throw blocked(merged);
        edits.push({ start: lines[i].start, end: lines[i].end, text: '' });
        if (!row) for (const c of lineCells(i)) edits.push({ start: c.start, end: c.end, text: '' });
      }
      grown = -lines.slice(op.at, end).reduce((sum, n) => sum + (Number(attrsAt(xml, n)[row ? 'h' : 'w']) || 0), 0);
    }
    const box = readBox(xml, xfrmOf(node));
    if (box) edits.push(...writeBox(xml, node, { ...box, w: Math.max(0, box.w + (row ? 0 : grown)), h: Math.max(0, box.h + (row ? grown : 0)) }));
    this.parts.set(op.slide, splice(xml, edits));
    this.pruneRels(op.slide, xml);
  }

  /** a16:rowId / a16:colId of a copied row or column get a number no other one has. */
  private freshTableIds(xml: string, raw: string): string {
    return raw.replace(/(<\w+:(?:rowId|colId)\b[^>]*\bval=")(\d+)"/g, (_all, head: string, val: string) => {
      let n = val;
      do n = String(otherNumber(n, 'table'));
      while (xml.includes(`val="${n}"`));
      return `${head}${n}"`;
    });
  }

  // ----- find and replace -----

  private *textBodies(notes: boolean): Generator<{ part: string; slide: string; shape?: string; cell?: [number, number]; xml: string; body: XNode }> {
    for (const { part } of this.slides()) {
      if (!this.slideLock(part)) {
        const { xml, list } = this.shapes(part);
        for (const { id, node } of list) {
          if (node.name === 'p:sp') {
            const body = kid(node, 'p:txBody');
            if (body && !isSet(shapeLocks(xml, node).noTextEdit)) yield { part, slide: part, shape: id, xml, body };
          }
          const rows = tableOf(node)?.kids.filter((k) => k.name === 'a:tr') ?? [];
          for (const [r, row] of rows.entries()) {
            for (const [c, tc] of row.kids.filter((k) => k.name === 'a:tc').entries()) {
              const body = kid(tc, 'a:txBody');
              const a = attrsAt(xml, tc);
              if (body && !isSet(a.hMerge) && !isSet(a.vMerge)) yield { part, slide: part, shape: id, cell: [r, c], xml, body };
            }
          }
        }
      }
      const notesPart = notes ? this.parts.relTarget(part, 'notesSlide') : undefined;
      const found = notesPart && this.notesEditable(notesPart) ? this.notesBody(notesPart) : undefined;
      if (found) yield { part: notesPart!, slide: part, ...found };
    }
  }

  private find(query: PptxFindQuery): { matches: PptxFindMatch[]; more: boolean } {
    const re = findPattern(query);
    const matches: PptxFindMatch[] = [];
    for (const { slide, shape, cell, xml, body } of this.textBodies(query.notes === true)) {
      for (const [paragraph, node] of body.kids.filter((k) => k.name === 'a:p').entries()) {
        for (const m of readPara(xml, node).text.matchAll(re)) {
          if (matches.length >= MAX_FIND_MATCHES) return { matches, more: true };
          matches.push(defined({ slide, shape, cell, paragraph, start: m.index, end: m.index + m[0].length }));
        }
      }
    }
    return { matches, more: false };
  }

  private replaceAll(query: PptxFindQuery, text: string): void {
    const re = findPattern(query);
    const edits = new Map<string, Splice[]>();
    for (const { part, xml, body } of this.textBodies(query.notes === true)) {
      for (const node of body.kids.filter((k) => k.name === 'a:p')) {
        const p = readPara(xml, node);
        const matches = [...p.text.matchAll(re)];
        if (matches.length === 0) continue;
        let { pieces } = p;
        let end = p.end;
        for (const m of matches.reverse()) {
          const [left, rest] = cutPieces(pieces, m.index);
          const [old, right] = cutPieces(rest, m[0].length);
          pieces = joinPieces([...left, ...newPieces(text, old[0].rPr), ...right]);
          if (pieces.length === 0) end = asEnd(old[0].rPr) || end;
        }
        const list = edits.get(part) ?? [];
        list.push({ start: node.start, end: node.end, text: paraXml({ ...p, pieces, end }) });
        edits.set(part, list);
      }
    }
    for (const [part, list] of edits) {
      const xml = this.text(part);
      this.parts.set(part, splice(xml, list));
      this.pruneRels(part, xml);
    }
  }

  // ----- charts -----

  private chart(slide: string, id: string): ChartModel {
    this.slide(slide);
    const lock = this.slideLock(slide);
    if (lock) throw blocked(lock);
    const shapes = this.shapes(slide);
    const { node } = this.shape(shapes, id);
    const rid = attrsAt(shapes.xml, path(node, 'a:graphic', 'a:graphicData', 'c:chart'))['r:id'];
    const rel = rid && this.parts.rels(slide).find((r) => r.id === rid && !r.external);
    const part = rel && this.parts.has(rel.target) ? this.parts.realName(rel.target) : undefined;
    const xml = part && this.parts.text(part);
    let model: ChartModel | undefined;
    try {
      model = part && xml ? readChartModel(part, xml, this.parts.tree(part)) : undefined;
    } catch {
      // damaged
    }
    if (!model) throw blocked('This object is not a chart that FileStudio can change.');
    return model;
  }

  /** The workbook inside the presentation that belongs to a chart. */
  private async chartSheet(model: ChartModel, area: ChartArea): Promise<{ part: string; sheet: ChartSheet }> {
    const rid = attrsAt(model.xml, kid(model.root, 'c:externalData'))['r:id'];
    const rel = this.parts.rels(model.part).find((r) => r.id === rid);
    if (!rel || rel.external || !/\.xlsx$/i.test(rel.target) || !this.parts.has(rel.target)) throw blocked('This chart has no workbook inside the presentation, so its numbers cannot be changed.');
    const part = this.parts.realName(rel.target);
    const users = this.parts.names().filter((n) => /^ppt\/charts\/_rels\//i.test(n) && (this.parts.text(n) ?? '').includes(part.slice(part.lastIndexOf('/') + 1)));
    if (users.length > 1) throw blocked(`Several charts use the same workbook. ${IN_POWERPOINT}`);
    return { part, sheet: await openChartSheet((await this.parts.bytes(part))!, area) };
  }

  private async chartView(slide: string, id: string): Promise<PptxChartView> {
    const model = this.chart(slide, id);
    const data = chartData(model);
    const typeLocked = chartTypeLock(model);
    let dataLocked: string | undefined;
    try {
      const area = chartArea(model);
      checkChartSheet((await this.chartSheet(model, area)).sheet, area, data);
    } catch (err) {
      if (!(err instanceof EngineRefusal)) throw err;
      dataLocked = err.message;
    }
    const title = chartTitle(model);
    return defined({ title: title === undefined ? (data.series.length === 1 ? data.series[0].name : '') : title, type: chartType(model), data, typeLocked, dataLocked });
  }

  private async editChart(op: Extract<PptxEditOp, { kind: 'chartEdit' }>): Promise<void> {
    let model = this.chart(op.slide, op.shape);
    const { part } = model;
    const write = (xml: string): void => {
      this.parts.set(part, xml);
      model = readChartModel(part, xml, this.parts.tree(part))!;
    };
    if (op.data) {
      const area = chartArea(model);
      const { part: book, sheet } = await this.chartSheet(model, area);
      checkChartSheet(sheet, area, chartData(model));
      if (JSON.stringify(op.data) !== JSON.stringify(chartData(model))) {
        const bytes = await withSheetData(sheet, area, op.data, numberCategories(model, op.data));
        write(withChartData(model, area, op.data));
        // The chart and the workbook say the same, read with the code that reads a file.
        const next = chartArea(model);
        checkChartSheet(await openChartSheet(bytes, next), next, op.data);
        if (bytes !== sheet.zip.buf) this.parts.set(book, bytes);
      }
    }
    if (op.type && op.type !== chartType(model)) {
      const lock = chartTypeLock(model);
      if (lock) throw blocked(lock);
      write(withChartType(model, op.type));
    }
    if (op.title !== undefined && op.title !== chartTitle(model)) write(withChartTitle(model, op.title || null));
  }

  // ----- after a change -----

  /** What verifyDeck would refuse is refused here: an edit that is accepted can also be saved. */
  private checkEdited(edits: readonly PartEdit[]): void {
    const { parts } = this;
    const changed = new Set(edits.map((e) => parts.realName(e.name)));
    const removed = edits.some((e) => !parts.has(e.name));
    let defect: string | undefined;
    for (const name of changed) {
      const xml = isTextPart(name) ? parts.text(name) : undefined;
      if (xml !== undefined) defect ??= xmlDefect(xml, name);
    }
    for (const name of removed ? parts.names() : changed) {
      if (parts.has(name)) defect ??= relsDefect(parts, this.original, name, changed.has(name));
    }
    for (const { part } of this.slides()) if (changed.has(part)) defect ??= slideDefect(parts, this.original, part);
    if (defect !== undefined) throw blocked(`The presentation is damaged here, and FileStudio could not save it after this change (${defect}). Nothing was changed.`);
  }

  private changeOf(undo: PptxUndo, direction: 'undo' | 'redo'): PptxEditChange {
    const names = new Set(undo.parts.map((p) => p.name.toLowerCase()));
    const deck = this.slides();
    const charts = [...names].some((n) => n.startsWith('ppt/charts/'));
    const notesChanged = [...names].some((n) => n.startsWith('ppt/notesslides/'));
    const change: PptxEditChange = {
      touched: deck.filter((s) => names.has(s.part.toLowerCase()) || (charts && this.parts.rels(s.part).some((r) => r.type === 'chart' && names.has(r.target.toLowerCase())))).map((s) => s.part),
      notes: notesChanged
        ? deck.filter((s) => names.has((this.parts.relTarget(s.part, 'notesSlide') ?? '').toLowerCase()) || names.has(relsOf(s.part).toLowerCase())).map((s) => s.part)
        : [],
    };
    const comments = deck.filter((s) => names.has(relsOf(s.part).toLowerCase()) || this.parts.rels(s.part).some((r) => r.type === 'comments' && names.has(r.target.toLowerCase()))).map((s) => s.part);
    if (comments.length > 0) change.comments = comments;
    if ([...names].some((n) => n.startsWith('ppt/slidemasters/'))) change.layouts = this.layoutList();
    const slides = this.slideList();
    const text = JSON.stringify(slides);
    if (text !== this.lastSlides) {
      this.lastSlides = text;
      change.slides = slides;
    }
    const sections = this.sectionList();
    const sectionText = JSON.stringify(sections);
    if (sectionText !== this.lastSections) {
      this.lastSections = sectionText;
      change.sections = sections;
    }
    const size = this.size();
    const sizeText = JSON.stringify(size);
    if (sizeText !== this.lastSize) {
      this.lastSize = sizeText;
      change.size = size;
      change.touched = deck.map((s) => s.part); // also those that only show their layout
    }
    const { select } = undo;
    if (select && deck.some((s) => s.part === select.slide)) {
      // After an undo the new shapes are gone again: only the ones that are there.
      const ids = direction === 'undo' && !this.slideLock(select.slide) ? this.shapes(select.slide).byId : undefined;
      change.select = { slide: select.slide, shapes: ids ? select.shapes.filter((id) => ids.has(id)) : select.shapes };
    }
    return change;
  }
}

const MAX_FIND_MATCHES = 10_000;
const EMPTY_SHAPE_TEXT = '<p:txBody><a:bodyPr rtlCol="0" anchor="ctr"/><a:lstStyle/><a:p><a:pPr algn="ctr"/></a:p></p:txBody>';
const regexText = (text: string): string => text.replace(/[.*+?^${}()|[\]\\]/g, '\\$&');

function findPattern(query: PptxFindQuery): RegExp {
  const text = regexText(query.text);
  return new RegExp(query.wholeWord ? `(?<![\\p{L}\\p{N}_])${text}(?![\\p{L}\\p{N}_])` : text, query.matchCase ? 'gu' : 'giu');
}

const canLink = (s: ShapeEntry): boolean => !!s.cNvPr && ['p:sp', 'p:pic', 'p:cxnSp'].includes(s.node.name) && !isMedia(s.node);

const NOT_IMPORTED = 'This slide shows a preview of other slides (Zoom) or has a control. It cannot be inserted.';
const cannotImport = (xml: string): boolean => /<(?:\w+:)?(?:sldZm|sectionZm|summaryZm|control)\b/.test(xml);

const isMedia = (node: XNode): boolean => (path(node, 'p:nvPicPr', 'p:nvPr')?.kids ?? []).some((k) => /^a:(?:videoFile|audioFile|wavAudioFile|audioCd|quickTimeFile)$/.test(k.name));

/** Objects with parts or numbers of their own that FileStudio does not know well enough to copy. */
const canCopy = (node: XNode): boolean =>
  node.name !== 'mc:AlternateContent' && ![...walkNodes(node)].some((n) => n.name === 'p:oleObj' || n.name === 'p:control' || n.name.endsWith(':relIds'));

/** What is cut off a picture (p:pic); undefined when it cannot be cropped here. */
function cropOf(xml: string, node: XNode): PptxCrop | undefined {
  const fill = kid(node, 'p:blipFill');
  const stretch = kid(fill, 'a:stretch');
  if (!fill || !kid(fill, 'a:blip') || !stretch || Object.keys(attrsAt(xml, kid(stretch, 'a:fillRect'))).length > 0) return undefined;
  if (isMedia(node) || isSet(shapeLocks(xml, node).noCrop)) return undefined;
  const a = attrsAt(xml, kid(fill, 'a:srcRect'));
  const [l, t, r, b] = [a.l, a.t, a.r, a.b].map((v) => (Number(v) || 0) / 100000);
  return l + r < 1 && t + b < 1 ? { l, t, r, b } : undefined;
}

/** Another number / GUID for a copy: from the old one, so the same edit always writes the same bytes. */
function otherNumber(old: string, salt: string): number {
  let h = 0x811c9dc5;
  for (const c of `${old} ${salt}`) h = Math.imul(h ^ c.codePointAt(0)!, 0x01000193) >>> 0;
  return (h % 0x7ffffffe) + 1;
}
const otherGuid = (old: string, salt: string): string =>
  `{${otherNumber(old, salt).toString(16).padStart(8, '0').toUpperCase()}${old.slice(9)}`;

const GROUP_HEAD =
  '<p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr><p:grpSpPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/>' +
  '<a:chOff x="0" y="0"/><a:chExt cx="0" cy="0"/></a:xfrm></p:grpSpPr>';

/** "Medium Style 2 - Accent 1", what PowerPoint gives a new table. */
const TABLE_STYLE_ID = '{5C22544A-7EE6-4342-B048-85BDC9FD1C3A}';
function tableStyleXml(): string {
  const fill = (color: string): string => `<a:fill><a:solidFill>${color}</a:solidFill></a:fill>`;
  const side = (name: string, w = 12700): string => `<a:${name}><a:ln w="${w}" cmpd="sng"><a:solidFill><a:schemeClr val="lt1"/></a:solidFill></a:ln></a:${name}>`;
  const accent = '<a:schemeClr val="accent1"/>';
  const light = (tint: number): string => `<a:schemeClr val="accent1"><a:tint val="${tint}"/></a:schemeClr>`;
  const font = (color: string, bold = ''): string => `<a:tcTxStyle${bold}><a:fontRef idx="minor"><a:prstClr val="black"/></a:fontRef><a:schemeClr val="${color}"/></a:tcTxStyle>`;
  const head = (name: string, border = ''): string => `<a:${name}>${font('lt1', ' b="on"')}<a:tcStyle><a:tcBdr>${border}</a:tcBdr>${fill(accent)}</a:tcStyle></a:${name}>`;
  const band = (name: string, on: boolean): string => `<a:${name}><a:tcStyle><a:tcBdr/>${on ? fill(light(40000)) : ''}</a:tcStyle></a:${name}>`;
  return (
    `<a:tblStyle styleId="${TABLE_STYLE_ID}" styleName="Medium Style 2 - Accent 1"><a:wholeTbl>${font('dk1')}<a:tcStyle><a:tcBdr>${['left', 'right', 'top', 'bottom', 'insideH', 'insideV'].map((n) => side(n)).join('')}</a:tcBdr>${fill(light(20000))}</a:tcStyle></a:wholeTbl>` +
    `${band('band1H', true)}${band('band2H', false)}${band('band1V', true)}${band('band2V', false)}${head('lastCol')}${head('firstCol')}${head('lastRow', side('top', 38100))}${head('firstRow', side('bottom', 38100))}</a:tblStyle>`
  );
}

const notesBodyShape = (id: number): string =>
  `<p:sp><p:nvSpPr><p:cNvPr id="${id}" name="Notes Placeholder ${id - 1}"/><p:cNvSpPr><a:spLocks noGrp="1"/></p:cNvSpPr><p:nvPr><p:ph type="body" idx="1"/></p:nvPr></p:nvSpPr>` +
  '<p:spPr/><p:txBody><a:bodyPr/><a:lstStyle/><a:p/></p:txBody></p:sp>';

function notesMasterXml(): string {
  const box = (x: number, y: number, cx: number, cy: number): string => `<a:xfrm><a:off x="${x}" y="${y}"/><a:ext cx="${cx}" cy="${cy}"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom>`;
  const levels = Array.from({ length: 9 }, (_v, i) =>
    `<a:lvl${i + 1}pPr marL="${i * INDENT_EMU}" algn="l" defTabSz="914400" rtl="0" eaLnBrk="1" latinLnBrk="0" hangingPunct="1"><a:defRPr sz="1200" kern="1200"><a:solidFill><a:schemeClr val="tx1"/></a:solidFill>` +
    `<a:latin typeface="+mn-lt"/><a:ea typeface="+mn-ea"/><a:cs typeface="+mn-cs"/></a:defRPr></a:lvl${i + 1}pPr>`).join('');
  return (
    `${XML_HEAD}<p:notesMaster ${PML_ROOT_ATTRS}><p:cSld><p:bg><p:bgRef idx="1001"><a:schemeClr val="bg1"/></p:bgRef></p:bg><p:spTree>${GROUP_HEAD}` +
    '<p:sp><p:nvSpPr><p:cNvPr id="2" name="Slide Image Placeholder 1"/><p:cNvSpPr><a:spLocks noGrp="1" noRot="1" noChangeAspect="1"/></p:cNvSpPr><p:nvPr><p:ph type="sldImg" idx="2"/></p:nvPr></p:nvSpPr>' +
    `<p:spPr>${box(685800, 1143000, 5486400, 3086100)}<a:noFill/><a:ln w="12700"><a:solidFill><a:prstClr val="black"/></a:solidFill></a:ln></p:spPr></p:sp>` +
    '<p:sp><p:nvSpPr><p:cNvPr id="3" name="Notes Placeholder 2"/><p:cNvSpPr><a:spLocks noGrp="1"/></p:cNvSpPr><p:nvPr><p:ph type="body" sz="quarter" idx="3"/></p:nvPr></p:nvSpPr>' +
    `<p:spPr>${box(685800, 4400550, 5486400, 3600450)}</p:spPr><p:txBody><a:bodyPr vert="horz" lIns="91440" tIns="45720" rIns="91440" bIns="45720" rtlCol="0"/><a:lstStyle/>` +
    '<a:p><a:pPr lvl="0"/><a:r><a:rPr lang="en-US"/><a:t>Click to edit Master text styles</a:t></a:r></a:p></p:txBody></p:sp></p:spTree></p:cSld>' +
    '<p:clrMap bg1="lt1" tx1="dk1" bg2="lt2" tx2="dk2" accent1="accent1" accent2="accent2" accent3="accent3" accent4="accent4" accent5="accent5" accent6="accent6" hlink="hlink" folHlink="folHlink"/>' +
    `<p:notesStyle>${levels}</p:notesStyle></p:notesMaster>`
  );
}

// ----- comments: two forms, the old one (PowerPoint 2007 - 2019) and the one of Microsoft 365 -----

const MAX_COMMENT = 20_000;
const MODERN_COMMENTS = 'http://schemas.microsoft.com/office/powerpoint/2018/8/main';
const MODERN_RELS = 'http://schemas.microsoft.com/office/2018/10/relationships';
const AUTHOR_RELS: readonly string[] = ['commentAuthors', 'authors'];
const UNKNOWN_COMMENTS = 'The comments of this slide are written in a way FileStudio does not know. Change them in PowerPoint.';
const newGuid = (): string => `{${randomUUID().toUpperCase()}}`;
const userName = (): string => {
  try {
    return userInfo().username.replace(/[\x00-\x1f]/g, '').trim() || 'Author';
  } catch {
    return 'Author'; // no account name
  }
};
const countComments = (list: readonly PptxComment[]): number => list.reduce((n, c) => n + 1 + countComments(c.replies), 0);
const modernParagraphs = (text: string): string =>
  text.split('\n').map((line) => `<a:p>${line ? `<a:r><a:rPr lang="en-US"/><a:t>${escText(line)}</a:t></a:r>` : ''}</a:p>`).join('');

type CommentAuthors = ReadonlyMap<string, string>;
interface CommentEntry {
  comment: PptxComment;
  node: XNode;
  /** The comment this one answers, or itself. */
  thread: XNode;
  /** Where its text is. */
  body?: XNode;
}
interface FoundComments {
  modern: boolean;
  list: PptxComment[];
  entries: Map<string, CommentEntry>;
}

/** Names of the authors by their ids. */
function readAuthors(parts: readonly string[]): CommentAuthors {
  const out = new Map<string, string>();
  for (const xml of parts) {
    for (const [tag] of xml.matchAll(/<(?:\w+:)?(?:cmAuthor|author)\s(?:[^>"']|"[^"]*"|'[^']*')*>/g)) {
      const a = attrsOf(tag);
      if (a.id) out.set(a.id, a.name ?? '');
    }
  }
  return out;
}

/** The comments of a part. undefined: damaged, or another form. */
function readComments(xml: string, authors: CommentAuthors): FoundComments | undefined {
  let root: XNode;
  try {
    root = parseXmlTree(xml);
  } catch {
    return undefined;
  }
  const modern = root.name === 'p188:cmLst' && attrsAt(xml, root)['xmlns:p188'] === MODERN_COMMENTS;
  if (!modern && (root.name !== 'p:cmLst' || attrsAt(xml, root)['xmlns:p'] !== PML_NAMESPACES.p)) return undefined;
  const entries = new Map<string, CommentEntry>();
  const list: PptxComment[] = [];
  const doubled = new Map<string, number>();
  /** Some programs give every comment the same number: each one is shown, and has its own id here. */
  const ownId = (id: string, taken: ReadonlyMap<string, unknown>): string => {
    if (!taken.has(id)) return id;
    const n = (doubled.get(id) ?? 1) + 1;
    doubled.set(id, n);
    return ownId(`${id}:${n}`, taken);
  };
  const add = (id: string, node: XNode, thread: XNode, body: XNode | undefined, text: string, more: Partial<PptxComment>, date: string): PptxComment => {
    const comment: PptxComment = { id, author: authors.get(attrsAt(xml, node).authorId ?? '') ?? '', date: Number.isNaN(Date.parse(date)) ? '' : date, text, ...more, replies: [] };
    entries.set(id, { comment, node, thread, ...(body ? { body } : {}) });
    return comment;
  };
  if (modern) {
    const read = (node: XNode, thread: XNode): PptxComment => {
      const a = attrsAt(xml, node);
      const id = ownId(a.id ?? '', entries);
      const body = kid(node, 'p188:txBody');
      let plain = body !== undefined;
      const text = (body?.kids ?? []).filter((k) => k.name === 'a:p').map((p) => p.kids.map((k) => {
        if (k.name === 'a:br') return '\n';
        if (k.name !== 'a:r' && k.name !== 'a:endParaRPr' && k.name !== 'a:pPr') plain = false;
        if (kid(k, 'a:rPr')?.kids.some((x) => /^a:hlink/.test(x.name))) plain = false;
        const t = kid(k, 'a:t');
        return t ? textIn(xml, t) : '';
      }).join('')).join('\n');
      // A task or a mention (@name) has a second place in the file that names the text.
      if (/mention|task/i.test(src(xml, kid(node, 'p188:extLst')))) plain = false;
      const created = a.created ?? '';
      return add(id, node, thread, body, text, { ...(a.status === 'resolved' || a.status === 'closed' ? { done: true } : {}), ...(plain ? {} : { fixed: 'This comment holds more than text (a link, a name or a task). Change it in PowerPoint.' }) }, /(?:Z|[+-]\d\d:\d\d)$/.test(created) ? created : `${created}Z`);
    };
    for (const node of root.kids) {
      const comment = node.name === 'p188:cm' ? read(node, node) : undefined;
      if (!comment) continue;
      list.push(comment);
      for (const reply of kid(node, 'p188:replyLst')?.kids ?? []) {
        const answer = reply.name === 'p188:reply' ? read(reply, node) : undefined;
        if (answer) comment.replies.push(answer);
      }
    }
    return { modern, list, entries };
  }
  const nodes = new Map<string, { node: XNode; parent?: string }>();
  const key = (node: XNode): string => {
    const a = attrsAt(xml, node);
    return `${a.authorId ?? ''}:${a.idx ?? ''}`;
  };
  for (const node of root.kids) {
    if (node.name !== 'p:cm') continue;
    const parent = [...walkNodes(node)].find((n) => n.name.endsWith(':parentCm'));
    nodes.set(ownId(key(node), nodes), { node, ...(parent ? { parent: key(parent) } : {}) });
  }
  const roots = new Map<string, string>();
  const rootOf = (id: string): string => {
    const way = new Set<string>();
    let at = id;
    while (!roots.has(at)) {
      way.add(at);
      const up = nodes.get(at)?.parent;
      if (up === undefined || !nodes.has(up)) roots.set(at, at);
      else if (way.has(up)) for (const x of way) roots.set(x, x); // a ring: each one stands alone
      else at = up;
    }
    const top = roots.get(at)!;
    for (const x of way) if (!roots.has(x)) roots.set(x, top);
    return roots.get(id)!;
  };
  for (const answers of [false, true]) {
    for (const [id, { node }] of nodes) {
      const top = rootOf(id);
      if ((top !== id) !== answers) continue;
      const body = kid(node, 'p:text');
      const place = answers ? [] : [attrsAt(xml, kid(node, 'p:pos'))].flatMap(({ x, y }) => (x && y ? [Number(x) / 8, Number(y) / 8] : []));
      const comment = add(id, node, nodes.get(top)!.node, body, body ? textIn(xml, body).replace(/\r\n?/g, '\n') : '', { ...(body ? {} : { fixed: UNKNOWN_COMMENTS }), ...(place.length && place.every(Number.isFinite) ? { at: [place[0], place[1]] } : {}) }, attrsAt(xml, node).dt ?? '');
      if (answers) entries.get(top)!.comment.replies.push(comment);
      else list.push(comment);
    }
  }
  return { modern, list, entries };
}

// ----- slide size -----

interface Resize {
  /** EMU. */
  from: { cx: number; cy: number };
  to: { cx: number; cy: number };
  scale: number;
  dx: number;
  dy: number;
}
/** drawing: the saved picture of a SmartArt. chart: only the text has a size there. */
type ResizeKind = 'slide' | 'layout' | 'master' | 'drawing' | 'chart';

/** Attributes with a length, by element; [name, value when it is missing] where the default has to be written. */
const TEXT_LENGTHS: Record<string, readonly string[]> = {
  'a:rPr': ['sz', 'spc'],
  'a:endParaRPr': ['sz', 'spc'],
  'a:defRPr': ['sz', 'spc'],
  'a:pPr': ['marL', 'marR', 'indent', 'defTabSz'],
  ...Object.fromEntries(Array.from({ length: 9 }, (_v, i) => [`a:lvl${i + 1}pPr`, ['marL', 'marR', 'indent', 'defTabSz']])),
  'a:tab': ['pos'],
  'a:spcPts': ['val'],
  'a:buSzPts': ['val'],
  'a:bodyPr': ['lIns', 'tIns', 'rIns', 'bIns', 'spcCol'],
  'a:tcPr': ['marL', 'marR', 'marT', 'marB'],
  'a:gridCol': ['w'],
  'a:tr': ['h'],
};
/** The least and the most the file format allows. (PowerPoint repairs a file with more.) `val`: of a:spcPts. */
const LENGTH_LIMITS: Record<string, readonly [number, number]> = {
  sz: [100, 400_000],
  spc: [-400_000, 400_000],
  val: [0, 158_400],
  marL: [-51_206_400, 51_206_400],
  marR: [-51_206_400, 51_206_400],
  indent: [-51_206_400, 51_206_400],
};
const BODY_INSETS = { lIns: '91440', tIns: '45720', rIns: '91440', bIns: '45720' };
const CELL_INSETS = { marL: '91440', marR: '91440', marT: '45720', marB: '45720' };

/** `node` of a part with everything in it at its place on a slide of the new size. */
function resizedPart(xml: string, node: XNode, m: Resize, kind: ResizeKind): string {
  const edits: Splice[] = [];
  const { scale } = m;
  const set = (n: XNode, attrs: Record<string, string | number>): void => {
    if (Object.keys(attrs).length > 0) edits.push({ start: n.start, end: n.openEnd, text: withAttrs(xml.slice(n.start, n.openEnd), attrs) });
  };
  const scaled = (a: Record<string, string>, names: readonly string[], el: string): Record<string, number> => Object.fromEntries(names.flatMap((name) => {
    const v = a[name] === undefined || a[name] === '' ? NaN : Number(a[name]);
    if (!Number.isFinite(v)) return []; // ('1in', as strict files can have it)
    const next = Math.round(v * scale);
    const [min, max] = LENGTH_LIMITS[el === 'a:buSzPts' ? 'sz' : name] ?? [-Infinity, Infinity];
    return [[name, Math.min(max, Math.max(min, next))]];
  }));
  const place = (xfrm: XNode, bands: boolean): void => {
    const [off, ext] = [kid(xfrm, 'a:off'), kid(xfrm, 'a:ext')];
    const box = readBox(xml, xfrm);
    if (!off || !ext || !box) return;
    const [dx, dy] = kind === 'drawing' ? [0, 0] : [m.dx, m.dy];
    // What goes from edge to edge in a layout (a band, a frame) still does.
    const side = (at: number, length: number, old: number, now: number, d: number): [number, number] =>
      (bands && !box.rot && at <= EMU_PER_PT && at + length >= old - EMU_PER_PT ? [at * scale, now + (length - old) * scale] : [at * scale + d, length * scale]);
    const [x, w] = side(box.x, box.w, m.from.cx, m.to.cx, dx);
    const [y, h] = side(box.y, box.h, m.from.cy, m.to.cy, dy);
    set(off, { x: Math.round(x), y: Math.round(y) });
    set(ext, { cx: Math.round(w), cy: Math.round(h) });
  };
  // (A title can reach over both edges after a change without scaling. It is no band then.)
  const isText = (shape: XNode): boolean => {
    const ph = placeholderOf(shape);
    return ph ? attrsAt(xml, ph).type !== 'pic' : [...walkNodes(shape)].some((k) => k.name === 'a:t');
  };
  /** `free`: its place is one on the slide, not one in a group. */
  const visit = (n: XNode, free: boolean, shape: XNode | undefined): void => {
    if (/xfrm$/i.test(n.name)) {
      if (free && kind !== 'chart' && !(/:grpSpPr$/.test(n.parent?.name ?? '') && /:spTree$/.test(n.parent?.parent?.name ?? ''))) place(n, (kind === 'layout' || kind === 'master') && shape !== undefined && (shape.name === 'p:sp' || shape.name === 'p:cxnSp') && !isText(shape));
      return;
    }
    if (n.name === 'p:animMotion') {
      const [fx, fy] = [(m.from.cx * scale) / m.to.cx, (m.from.cy * scale) / m.to.cy];
      const a = attrsAt(xml, n).path;
      let i = 0;
      if (a && !a.includes('#')) set(n, { path: a.replace(/-?(?:\d+\.?\d*|\.\d+)(?:[eE][-+]?\d+)?/g, (v) => String(Number((Number(v) * (i++ % 2 ? fy : fx)).toFixed(5)))) });
      for (const k of n.kids) {
        const p = attrsAt(xml, k);
        if (/^p:(?:by|from|to|rCtr)$/.test(k.name) && p.x !== undefined && p.y !== undefined) set(k, { x: Math.round(Number(p.x) * fx), y: Math.round(Number(p.y) * fy) });
      }
      for (const k of n.kids) if (k.name === 'p:cBhvr') visit(k, free, shape);
      return;
    }
    const names = scale === 1 ? undefined : TEXT_LENGTHS[n.name];
    if (names) {
      // (A placeholder takes its margins from the layout or master.)
      const inCell = n.parent?.parent?.name === 'a:tc';
      const own = kind !== 'chart' && shape && /:sp$/.test(shape.name) && (kind === 'master' || kind === 'drawing' || !placeholderOf(shape));
      const base = n.name === 'a:tcPr' ? CELL_INSETS : n.name === 'a:bodyPr' && own && !inCell ? BODY_INSETS : {};
      set(n, scaled({ ...base, ...attrsAt(xml, n) }, names, n.name));
    }
    if (n.name === 'a:tc' && scale !== 1 && !kid(n, 'a:tcPr')) edits.push(insertInto(xml, n, withAttrs('<a:tcPr/>', scaled(CELL_INSETS, TEXT_LENGTHS['a:tcPr'], 'a:tcPr')), kid(n, 'a:extLst')));
    const inShape = /:(?:sp|cxnSp|pic|graphicFrame|contentPart|grpSp)$/.test(n.name) ? n : shape;
    for (const k of n.kids) visit(k, free && (!/:grpSp$/.test(n.name) || /:grpSpPr$/.test(k.name)), inShape);
  };
  visit(node, true, undefined);
  return splice(xml, edits);
}

const SECTION_EXT = '{521415D9-36F7-43E2-AB2F-B90AF26B5E84}';
const sectionNode = (root: XNode): XNode | undefined =>
  root.kids.find((k) => k.name === 'p:extLst')?.kids.flatMap((ext) => ext.kids).find((n) => n.name.endsWith(':sectionLst'));
const isSection = (n: XNode): boolean => n.name.endsWith(':section');
const sectionLists = (lst: XNode): XNode[] => lst.kids.filter(isSection).flatMap((s) => s.kids.filter((k) => k.name.endsWith(':sldIdLst')));

/** The id of each section; one without an id of its own gets its number (so a real id never starts with '#'). */
function sectionIds(xml: string, sections: readonly XNode[]): string[] {
  const ids = sections.map((n) => attrsAt(xml, n).id ?? '');
  const seen = new Set<string>();
  return ids.map((id, i) => {
    if (!id || id.startsWith('#') || id.length > 64 || seen.has(id)) return `#${i}`;
    seen.add(id);
    return id;
  });
}

/** The sections of a presentation.xml; `slides`: the ids (p:sldId) of its slides in order. */
function sectionsOf(xml: string, root: XNode, slides: readonly string[]): PptxSection[] {
  const all = sectionNode(root)?.kids.filter(isSection) ?? [];
  const ids = sectionIds(xml, all);
  const at = new Map(slides.map((id, i) => [id, i]));
  let start = 0;
  return all.map((node, i) => {
    const own = node.kids.filter((k) => k.name.endsWith(':sldIdLst')).flatMap((l) => l.kids.flatMap((k) => at.get(attrsAt(xml, k).id ?? '') ?? []));
    // An empty section stands behind the slides of the one before it.
    const section = { id: ids[i], name: attrsAt(xml, node).name ?? '', start: own.length > 0 ? Math.max(start, own.reduce((a, b) => Math.min(a, b))) : start };
    start = own.length > 0 ? Math.max(start, own.reduce((a, b) => Math.max(a, b)) + 1) : start;
    return section;
  });
}

/** The slides in deck order (entries of p:sldIdLst whose slide part exists; a part named twice counts once). */
function deckSlides(parts: DeckParts): DeckSlideRef[] {
  const xml = parts.text(PRESENTATION)!;
  const rels = new Map(parts.rels(PRESENTATION).filter((r) => r.type === 'slide' && !r.external).map((r) => [r.id, r.target]));
  const seen = new Set<string>();
  return (kid(parts.tree(PRESENTATION), 'p:sldIdLst')?.kids ?? []).flatMap((node) => {
    const a = attrsAt(xml, node);
    const target = rels.get(a['r:id'] ?? '');
    if (!target || !parts.has(target) || seen.has(target.toLowerCase())) return [];
    seen.add(target.toLowerCase());
    return [{ part: parts.realName(target), id: a.id ?? '', rid: a['r:id'], node }];
  });
}

/** A small package with one slide and what it needs, for renderPptx: the slide as it is now, drawn by the normal viewer code. */
async function slidePackage(parts: DeckParts, slide: string): Promise<Uint8Array> {
  const zip = new JSZip();
  const names = new Set<string>([slide]);
  const todo = [slide];
  const skip = new Set(['slide', 'notesSlide', 'notesMaster', 'comments', 'package', 'video', 'audio', 'media', 'font', 'customXml']);
  while (todo.length > 0) {
    const part = todo.pop()!;
    for (const rel of parts.rels(part)) {
      if (rel.external || skip.has(rel.type) || (rel.type === 'slideLayout' && part !== slide) || !parts.has(rel.target)) continue;
      const name = parts.realName(rel.target);
      if (names.has(name)) continue;
      names.add(name);
      todo.push(name);
    }
  }
  for (const name of parts.names()) if (/^ppt\/(?:theme\/|tableStyles\.xml$)/i.test(name)) names.add(name);
  for (const name of names) {
    if (name === slide) {
      // With the ids the shapes are addressed by (a damaged slide as it is).
      const xml = parts.text(name);
      try {
        zip.file(name, xml === undefined ? new Uint8Array(0) : splice(xml, readShapes(xml, parts.tree(name)).idFixes));
      } catch {
        zip.file(name, xml ?? '');
      }
    } else zip.file(name, (await parts.bytes(name).catch(() => undefined)) ?? new Uint8Array(0));
    const rels = parts.text(relsOf(name));
    if (rels !== undefined) zip.file(relsOf(name), rels);
  }
  zip.file('_rels/.rels', parts.text('_rels/.rels')!);
  zip.file(relsOf(PRESENTATION), parts.text(relsOf(PRESENTATION))!);
  const ref = deckSlides(parts).find((s) => s.part === slide)!;
  const xml = parts.text(PRESENTATION)!;
  const list = kid(parts.tree(PRESENTATION), 'p:sldIdLst')!;
  zip.file(PRESENTATION, splice(xml, [{ start: list.openEnd, end: list.closeStart, text: src(xml, ref.node) }]));
  const types = parts.text(CONTENT_TYPES)!;
  const others = parts.tree(CONTENT_TYPES).kids.filter((k) => {
    const a = attrsAt(types, k);
    return a.ContentType === SLIDE_CONTENT_TYPE && a.PartName?.toLowerCase() !== `/${slide}`.toLowerCase();
  });
  zip.file(CONTENT_TYPES, splice(types, others.map((k) => ({ start: k.start, end: k.end, text: '' }))));
  return zip.generateAsync({ type: 'uint8array' });
}

// ----- build and verify -----

async function buildDeck(base: Uint8Array, parts: DeckParts, onYield: () => void): Promise<EngineBuild> {
  const changes = new Map<string, readonly Uint8Array[] | null>();
  const added: Array<{ name: string; parts: readonly Uint8Array[] }> = [];
  const names = { changed: [] as string[], added: [] as string[], removed: [] as string[] };
  // In name order, so the same state always gives the same bytes.
  for (const [, { name, data }] of [...parts.over].sort(([a], [b]) => (a < b ? -1 : 1))) {
    const bytes = data === null ? null : [typeof data === 'string' ? Buffer.from(data, 'utf8') : data];
    if (parts.zip.get(name)) {
      changes.set(name, bytes);
      names[bytes ? 'changed' : 'removed'].push(name);
    } else if (bytes) {
      added.push({ name, parts: bytes });
      names.added.push(name);
    }
  }
  if (changes.size === 0 && added.length === 0) return { bytes: base, parts: names };
  const { bytes } = await writeZip(parts.zip, changes, { added, onYield });
  return { bytes, parts: names };
}

/** Text of every shape and cell of a slide or notes page, read without the edit code (for verify). */
const allTexts = (xml: string): string => JSON.stringify(paragraphs(xml));

/** Opens the built file as a new one and compares it with the state it was built from. */
async function verifyDeck(bytes: Uint8Array, want: DeckParts, o: { purpose: 'save' | 'backup'; onYield(): void }): Promise<void> {
  const fail = (what: string): never => {
    throw new Error(`check of the new file failed: ${what}`);
  };
  const got = await openDeckParts(bytes, o.onYield);
  const wantNames = want.names().map((n) => n.toLowerCase()).sort();
  const gotNames = got.names().map((n) => n.toLowerCase()).sort();
  if (wantNames.join('\n') !== gotNames.join('\n')) fail('the parts of the file are not the expected ones');
  for (const { name, data } of want.over.values()) {
    if (data === null) continue;
    const now = await got.bytes(name);
    if (!now || Buffer.compare(now, typeof data === 'string' ? Buffer.from(data, 'utf8') : data) !== 0) fail(`${name} has other content`);
    const defect = typeof data === 'string' ? xmlDefect(data, name) : undefined;
    if (defect !== undefined) fail(defect);
    if (!got.contentType(name)) fail(`${name} has no content type`);
  }
  // Content types and relationships that this edit wrote lead to parts that exist.
  const types = got.text(CONTENT_TYPES)!;
  const lost = new Set(want.zip.entries.map((e) => `/${e.name}`.toLowerCase()).filter((n) => !got.has(n.slice(1))));
  for (const node of got.tree(CONTENT_TYPES).kids) if (lost.has(attrsAt(types, node).PartName?.toLowerCase() ?? '')) fail('a removed part still has a content type');
  const original = new DeckParts(want.zip, want.baseTexts);
  for (const name of got.names()) {
    const defect = relsDefect(got, original, name, want.over.has(name.toLowerCase()));
    if (defect !== undefined) fail(defect);
  }
  const wantSlides = deckSlides(want);
  const gotSlides = deckSlides(got);
  if (wantSlides.map((s) => s.part).join() !== gotSlides.map((s) => s.part).join()) fail('the slides are not in the expected order');
  if (want.over.has(PRESENTATION) && new Set(gotSlides.map((s) => s.id)).size !== gotSlides.length) fail('two slides have the same number');
  for (const { part } of gotSlides) {
    o.onYield();
    if (allTexts(want.text(part) ?? '') !== allTexts(got.text(part) ?? '')) fail(`the text of ${part} is different`);
    if (!want.over.has(part.toLowerCase())) continue;
    const defect = slideDefect(got, original, part);
    if (defect !== undefined) fail(defect);
  }
}

/** Something wrong in the relationships `name` (a .rels part) that the original file does not have as well. `changed`: by an edit. */
function relsDefect(parts: DeckParts, original: DeckParts, name: string, changed: boolean): string | undefined {
  const m = /^(.*\/|)_rels\/([^/]*)\.rels$/i.exec(name);
  if (!m) return undefined;
  const owner = m[1] + m[2];
  if (owner && !parts.has(owner) && original.has(owner)) return `${name} has lost its part`;
  const ids = new Set<string>();
  for (const rel of parts.rels(owner)) {
    if (changed && ids.has(rel.id)) return `${name} has the id ${rel.id} twice`;
    ids.add(rel.id);
    if (rel.external || parts.has(rel.target)) continue;
    // A copied slide has the dead relationships of the slide it was copied from: the original file has them somewhere too.
    if (original.has(rel.target) || (changed && !originalRels(original).some((r) => r.target.toLowerCase() === rel.target.toLowerCase()))) return `${name} leads to ${rel.target}, which is not there`;
  }
  return undefined;
}

const originalRels = (original: DeckParts): Relationship[] => original.names().flatMap((name) => {
  const m = /^(.*\/|)_rels\/([^/]*)\.rels$/i.exec(name);
  return m ? original.rels(m[1] + m[2]) : [];
});

/** r:… ids of a slide that have no relationship. */
function deadIds(parts: DeckParts, part: string): string[] {
  const ids = new Set(parts.rels(part).map((r) => r.id));
  return [...(parts.text(part) ?? '').matchAll(/\sr:\w+="([^"]+)"/g)].map((m) => m[1]).filter((id) => !ids.has(id));
}

/** Something wrong in a changed slide that no slide of the original file has as well. */
function slideDefect(parts: DeckParts, original: DeckParts, part: string): string | undefined {
  const dead = deadIds(parts, part);
  if (dead.length > 0) {
    const old = new Set((original.has(part) ? [part] : deckSlides(original).map((s) => s.part)).flatMap((p) => deadIds(original, p)));
    const id = dead.find((x) => !old.has(x));
    if (id !== undefined) return `${part} uses the relationship ${id}, which is not there`;
  }
  try {
    if (readShapes(parts.text(part)!, parts.tree(part)).idFixes.length > 0) return `${part} has two objects with the same id`;
  } catch (err) {
    return `${part}: ${err instanceof Error ? err.message : String(err)}`;
  }
  return undefined;
}

/** Well-formed XML with every prefix declared, checked by a parser that shares nothing with the edit code. */
function xmlDefect(xml: string, where: string): string | undefined {
  const parser = new SaxesParser({ xmlns: true });
  let error: string | undefined;
  parser.on('error', (err: Error) => {
    error ??= err.message;
  });
  parser.write(xml.replace(/^\ufeff/, '')).close();
  return error === undefined ? undefined : `${where} is not well-formed (${error})`;
}

/** Opens a presentation for editing (EngineLoader). Throws EngineRefusal for a file that must stay view-only. */
export async function openPptxEngine(base: Uint8Array, _context: EngineContext): Promise<EditEngine<PptxEditOp, PptxEditChange>> {
  return new PptxEditEngine(await openDeckParts(base), base);
}
