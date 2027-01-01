// (0.2.5) Simple shapes, lines and text boxes of a worksheet, as elements that the slide drawing of the webview can draw.
// They are only shown. Pure module (no `vscode` import).
import { xmlEscapeAttr, xmlEscapeText, type WorkbookModel } from './sheet';
import { attr, kid, kidsOf, parseTree, textOf, type XNode } from './sheet-draw';

const PT = 12_700;
const MAX_SHAPE_CHARS = 200_000;
const MAX_TEXT_CHARS = 20_000;
/** The geometries the webview draws. */
const SHAPES: ReadonlySet<string> = new Set([
  'rect', 'roundRect', 'ellipse', 'triangle', 'rtTriangle', 'diamond', 'parallelogram', 'trapezoid', 'pentagon', 'hexagon', 'octagon', 'chevron', 'homePlate',
  'rightArrow', 'leftArrow', 'upArrow', 'downArrow', 'star5', 'wedgeRectCallout', 'wedgeRoundRectCallout', 'wedgeEllipseCallout',
]);
const LINES: ReadonlySet<string> = new Set(['line', 'straightConnector1', 'bentConnector2', 'bentConnector3', 'bentConnector4', 'bentConnector5', 'curvedConnector2', 'curvedConnector3', 'curvedConnector4', 'curvedConnector5']);
const SAME: Readonly<Record<string, string>> = {
  flowChartProcess: 'rect', flowChartAlternateProcess: 'roundRect', flowChartTerminator: 'roundRect', flowChartDecision: 'diamond', flowChartConnector: 'ellipse', flowChartInputOutput: 'parallelogram',
};
const SCHEME = ['lt1', 'dk1', 'lt2', 'dk2', 'accent1', 'accent2', 'accent3', 'accent4', 'accent5', 'accent6', 'hlink', 'folHlink'];
const MAPPED: Readonly<Record<string, string>> = { bg1: 'lt1', tx1: 'dk1', bg2: 'lt2', tx2: 'dk2' };
const NAMED: Readonly<Record<string, string>> = { black: '000000', white: 'FFFFFF', red: 'FF0000', green: '008000', blue: '0000FF', yellow: 'FFFF00', gray: '808080', orange: 'FFA500' };
/** Dash kinds as the slide reader names them. */
const DASHES: Readonly<Record<string, string>> = {
  dash: '5', dashDot: '5, 5, 1, 5', dot: '1, 5', lgDash: '10, 5', lgDashDot: '10, 5, 1, 5', lgDashDotDot: '10, 5, 1, 5, 1, 5', sysDash: '5, 2', sysDashDot: '5, 2, 1, 5', sysDashDotDot: '5, 2, 1, 5, 1, 5', sysDot: '2, 5',
};

/** One shape for the webview; the size comes from its place in the grid. */
export interface ShapeView {
  type: 'shape';
  shapType: string;
  keypoints?: Record<string, number>;
  rotate?: number;
  isFlipH?: true;
  isFlipV?: true;
  fill?: { type: 'color'; value: string } | { type: 'gradient'; value: { rot: number; colors: { pos: string; color: string }[] } };
  borderColor?: string;
  borderWidth?: number;
  borderStrokeDasharray?: string;
  headEnd?: { type: string };
  tailEnd?: { type: string };
  /** HTML (the webview sanitises it). */
  content?: string;
  vAlign: 'up' | 'mid' | 'down';
  textInset?: { l: number; t: number; r: number; b: number };
  wrap?: false;
  isVertical?: true;
  vert270?: true;
  /** The plain text, for the description. */
  text: string;
}

/** Characters a picture (SVG) cannot have: one of them, also as `&#1;`, would break it. */
const NOT_XML = /[\0-\x08\x0B\x0C\x0E-\x1F\uFFFE\uFFFF\p{Cs}]/gu;
const on = (v: string | undefined): boolean => v === '1' || v === 'true';

/** The XML of a shape or line that can be shown ('' = something else, such as a group or a hidden object). */
export function shapeXml(xml: string, anchor: XNode): string {
  const n = kid(anchor, 'sp') ?? kid(anchor, 'cxnSp');
  const props = n && (kid(n, 'nvSpPr', 'cNvPr') ?? kid(n, 'nvCxnSpPr', 'cNvPr'));
  return n && props && !on(attr(xml, props, 'hidden')) && n.end - n.start <= MAX_SHAPE_CHARS ? xml.slice(n.start, n.end) : '';
}

/** The first colour in `n` as '#RRGGBB' or '#RRGGBBAA' ('' = none). */
function colorOf(m: WorkbookModel, xml: string, n: XNode | undefined): string {
  const c = n?.kids.find((k) => /Clr$/.test(k.local));
  if (!c) return '';
  const val = attr(xml, c, 'val') ?? '';
  const scheme = SCHEME.indexOf(MAPPED[val] ?? val);
  const hex = c.local === 'srgbClr' ? `#${val}` : c.local === 'sysClr' ? `#${attr(xml, c, 'lastClr') ?? ''}` : c.local === 'schemeClr' ? (scheme < 0 ? '' : (m.colorHex({ theme: scheme }) ?? '')) : c.local === 'prstClr' ? `#${NAMED[val] ?? ''}` : '';
  if (!/^#[0-9a-f]{6}$/i.test(hex)) return '';
  let rgb = [1, 3, 5].map((i) => parseInt(hex.slice(i, i + 2), 16) / 255);
  let alpha = 1;
  const toLinear = (x: number): number => (x <= 0.04045 ? x / 12.92 : ((x + 0.055) / 1.055) ** 2.4);
  const fromLinear = (x: number): number => (x <= 0.0031308 ? x * 12.92 : 1.055 * x ** (1 / 2.4) - 0.055);
  for (const k of c.kids) {
    const v = Number(attr(xml, k, 'val')) / 100_000;
    if (!Number.isFinite(v)) continue;
    if (k.local === 'alpha') alpha = v;
    else if (k.local === 'shade') rgb = rgb.map((x) => fromLinear(toLinear(x) * v));
    else if (k.local === 'tint') rgb = rgb.map((x) => fromLinear(toLinear(x) * v + 1 - v));
    else if (k.local === 'lumMod' || k.local === 'lumOff') {
      const [lo, hi] = [Math.min(...rgb), Math.max(...rgb)];
      const l = (lo + hi) / 2;
      const next = Math.min(1, Math.max(0, k.local === 'lumMod' ? l * v : l + v));
      // The same hue and saturation at the new lightness.
      const room = (x: number): number => 1 - Math.abs(2 * x - 1);
      const by = room(l) ? room(next) / room(l) : 0;
      rgb = rgb.map((x) => next + (x - l) * by);
    }
  }
  const two = (x: number): string => Math.round(Math.min(1, Math.max(0, x)) * 255).toString(16).padStart(2, '0');
  return `#${[...rgb, ...(alpha < 1 ? [alpha] : [])].map(two).join('')}`.toUpperCase();
}

function fillOf(m: WorkbookModel, xml: string, sp: XNode, spPr: XNode | undefined): ShapeView['fill'] {
  if (kid(spPr, 'noFill')) return undefined;
  const grad = kid(spPr, 'gradFill');
  const colors = kidsOf(kid(grad, 'gsLst'), 'gs').map((g) => ({ pos: `${Number(attr(xml, g, 'pos') ?? 0) / 1000}%`, color: colorOf(m, xml, g) })).filter((g) => g.color);
  if (colors.length) return { type: 'gradient', value: { rot: Number(attr(xml, kid(grad, 'lin'), 'ang') ?? 0) / 60_000, colors } };
  const ref = kid(sp, 'style', 'fillRef');
  const value = colorOf(m, xml, kid(spPr, 'solidFill')) || (!spPr?.kids.some((k) => /Fill$/.test(k.local)) && Number(attr(xml, ref, 'idx')) > 0 ? colorOf(m, xml, ref) : '');
  return value ? { type: 'color', value } : undefined;
}

function textHtml(m: WorkbookModel, xml: string, sp: XNode): { html: string; text: string } {
  const body = kid(sp, 'txBody');
  const base = colorOf(m, xml, kid(sp, 'style', 'fontRef')) || m.colorHex({ theme: 1 }) || '#000000';
  let text = '';
  const html = kidsOf(body, 'p').map((p) => {
    const pPr = kid(p, 'pPr');
    const align = { ctr: 'center', r: 'right', just: 'justify' }[attr(xml, pPr, 'algn') ?? ''];
    const size = (n: XNode | undefined): number => Number(attr(xml, n, 'sz') ?? 1100) / 100 || 11;
    const runs = p.kids.map((r) => {
      if (text.length > MAX_TEXT_CHARS) return '';
      if (r.local === 'br') {
        text += '\n';
        return '<br>';
      }
      if (r.local !== 'r' && r.local !== 'fld') return '';
      const t = textOf(xml, kid(r, 't'));
      const rPr = kid(r, 'rPr');
      const is = (name: string): boolean => on(attr(xml, rPr, name));
      const under = attr(xml, rPr, 'u');
      const strike = attr(xml, rPr, 'strike');
      const lines = [under && under !== 'none' ? 'underline' : '', strike && strike !== 'noStrike' ? 'line-through' : ''].filter(Boolean).join(' ');
      const face = attr(xml, kid(rPr, 'latin'), 'typeface') ?? '';
      const css = [
        `font-size:${size(rPr)}pt`, `color:${colorOf(m, xml, kid(rPr, 'solidFill')) || base}`, `font-family:${/^[\w .-]+$/.test(face) ? face : 'Calibri'}`,
        is('b') ? 'font-weight:bold' : '', is('i') ? 'font-style:italic' : '', lines ? `text-decoration:${lines}` : '',
      ].filter(Boolean).join(';');
      text += t;
      return `<span style="${xmlEscapeAttr(css)}">${xmlEscapeText(t)}</span>`;
    }).join('');
    const bullet = runs && attr(xml, kid(pPr, 'buChar'), 'char');
    text += '\n';
    return `<p${align ? ` style="text-align:${align}"` : ''}>${bullet ? xmlEscapeText(`${bullet} `) : ''}${runs || `<span style="font-size:${size(kid(p, 'endParaRPr'))}pt">\u200b</span>`}</p>`;
  }).join('');
  return { html: html.replace(NOT_XML, ''), text: text.trim() };
}

/** A shape as the webview draws it (undefined = a form it cannot draw). */
export function shapeView(m: WorkbookModel, xml: string): ShapeView | undefined {
  const sp = parseTree(xml, 'the shape');
  const spPr = kid(sp, 'spPr');
  const geom = kid(spPr, 'prstGeom');
  const prst = attr(xml, geom, 'prst') ?? '';
  const shapType = SAME[prst] ?? prst;
  const known = SHAPES.has(shapType) || LINES.has(shapType);
  const { html, text } = textHtml(m, xml, sp);
  if (!known && !text) return undefined;
  const body = kid(sp, 'txBody', 'bodyPr');
  const inset = (name: string, fallback: number): number => Number(attr(xml, body, name) ?? fallback * PT) / PT;
  const out: ShapeView = { type: 'shape', shapType: known ? shapType : 'rect', text, vAlign: ({ ctr: 'mid', b: 'down' } as const)[attr(xml, body, 'anchor') ?? ''] ?? 'up' };
  const xfrm = kid(spPr, 'xfrm');
  const rot = Number(attr(xml, xfrm, 'rot') ?? 0) / 60_000;
  if (rot && Number.isFinite(rot)) out.rotate = ((rot % 360) + 360) % 360;
  if (on(attr(xml, xfrm, 'flipH'))) out.isFlipH = true;
  if (on(attr(xml, xfrm, 'flipV'))) out.isFlipV = true;
  const adjust = kidsOf(kid(geom, 'avLst'), 'gd').map((g) => [attr(xml, g, 'name') ?? '', Number(/^val (-?\d+)$/.exec(attr(xml, g, 'fmla') ?? '')?.[1] ?? NaN) / 50_000] as const).filter(([, v]) => !Number.isNaN(v));
  if (prst === 'flowChartTerminator') adjust.push(['adj', 1]);
  if (adjust.length) out.keypoints = Object.fromEntries(adjust);
  if (known) {
    out.fill = LINES.has(shapType) ? undefined : fillOf(m, xml, sp, spPr);
    const ln = kid(spPr, 'ln');
    const ref = kid(sp, 'style', 'lnRef');
    const idx = Number(attr(xml, ref, 'idx') ?? 0);
    const color = kid(ln, 'noFill') ? '' : colorOf(m, xml, kid(ln, 'solidFill')) || (idx > 0 ? colorOf(m, xml, ref) : '');
    if (color) {
      out.borderColor = color;
      out.borderWidth = Number(attr(xml, ln, 'w') ?? [9525, 6350, 12_700, 19_050][idx] ?? 9525) / PT;
      const dash = DASHES[attr(xml, kid(ln, 'prstDash'), 'val') ?? ''];
      if (dash) out.borderStrokeDasharray = dash;
      for (const end of ['headEnd', 'tailEnd'] as const) {
        const type = attr(xml, kid(ln, end), 'type');
        if (type && type !== 'none') out[end] = { type };
      }
    }
  }
  if (text) {
    out.content = html;
    out.textInset = { l: inset('lIns', 7.2), t: inset('tIns', 3.6), r: inset('rIns', 7.2), b: inset('bIns', 3.6) };
    if (attr(xml, body, 'wrap') === 'none') out.wrap = false;
    const vert = attr(xml, body, 'vert') ?? 'horz';
    if (vert !== 'horz') out.isVertical = true;
    if (vert === 'vert270') out.vert270 = true;
  }
  return out.fill || out.borderColor || text ? out : undefined;
}
