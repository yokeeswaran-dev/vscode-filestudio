// (0.2.5) What a delimited-text view offers besides edits: the column filter, the facts of a column, and the table as an
// Excel workbook, JSON or a Markdown table. Pure functions over the parsed records; nothing here changes the file.
import JSZip from 'jszip';
import { csvNumber } from './sheet';

export type CsvExportFormat = 'xlsx' | 'json' | 'md';

export interface ColumnFacts {
  /** Rows that were read (without the header). */
  rows: number;
  /** Some rows were left out: a filter hides them. */
  shownOnly?: true;
  filled: number;
  empty: number;
  /** Different values. */
  unique: number;
  numbers: number;
  sum?: number;
  avg?: number;
  min?: number;
  max?: number;
}

/** The reason a table cannot be written in a format (a text for the user). */
export class CsvExportError extends Error {}

/** Called between two parts of a long export, so the extension host can do other work. */
type Pause = () => Promise<void>;
const PAUSE_ROWS = 5000;

// ----- filter -----

/** Case and spaces at the ends do not matter (the same rule as the xlsx filter and the webview's filterKey). */
export const csvFilterKey = (text: string): string => text.replace(/^ +| +$/g, '').toUpperCase();

/** One filtered column: the rows whose text is in `texts` are the shown ones (`keep`) or the hidden ones. */
export interface CsvColumnFilter {
  keep: boolean;
  texts: Set<string>;
}

/** The rows [start, end) the filters hide. Row 1 is the header and stays; every filter must keep a row. */
export function csvHiddenRows(rows: readonly (readonly string[])[], rowCount: number, cols: ReadonlyMap<number, CsvColumnFilter>): [number, number][] {
  const hidden: [number, number][] = [];
  for (let r = 1; r < rowCount; r++) {
    let hide = false;
    for (const [c, f] of cols) if (f.texts.has(csvFilterKey(rows[r][c] ?? '')) !== f.keep) hide = true;
    if (!hide) continue;
    const last = hidden[hidden.length - 1];
    if (last && last[1] === r) last[1] = r + 1;
    else hidden.push([r, r + 1]);
  }
  return hidden;
}

/** The values of a column for the filter dialog: numbers by value, then texts A to Z, blanks last. */
export function csvColumnValues(rows: readonly (readonly string[])[], rowCount: number, col: number, delimiter: string, max: number): { values: { text: string; count: number }[]; truncated?: true } {
  const seen = new Map<string, { text: string; count: number; num: number | undefined }>();
  for (let r = 1; r < rowCount; r++) {
    const text = rows[r][col] ?? '';
    const key = csvFilterKey(text);
    const v = seen.get(key);
    if (v) v.count++;
    else seen.set(key, { text: key === '' ? '' : text, count: 1, num: csvNumber(text, delimiter) });
  }
  const collator = new Intl.Collator('en', { sensitivity: 'base' });
  const rank = (v: { text: string; num: number | undefined }): number => (v.text === '' ? 2 : v.num !== undefined ? 0 : 1);
  type Value = { text: string; count: number; num: number | undefined };
  const order = (a: Value, b: Value): number => rank(a) - rank(b) || (a.num !== undefined && b.num !== undefined ? a.num - b.num : collator.compare(a.text, b.text));
  // Only the first `max` are listed: sorting all of 300,000 different texts would block the host for seconds.
  let list: Value[] = [];
  let last: Value | undefined;
  for (const v of seen.values()) {
    if (last && order(v, last) >= 0) continue;
    list.push(v);
    if (list.length < 2 * max) continue;
    list = list.sort(order).slice(0, max);
    last = list[max - 1];
  }
  list = list.sort(order).slice(0, max);
  return { values: list.map(({ text, count }) => ({ text, count })), ...(seen.size > max ? { truncated: true as const } : {}) };
}

// ----- facts -----

/** Counts and sums of one column, without row 1 (the header) and without the rows in `hidden`. */
export function csvColumnFacts(rows: readonly (readonly string[])[], rowCount: number, col: number, delimiter: string, hidden: readonly (readonly [number, number])[] = []): ColumnFacts {
  const facts: ColumnFacts = { rows: 0, filled: 0, empty: 0, unique: 0, numbers: 0 };
  const unique = new Set<string>();
  let sum = 0;
  let lost = 0; // Neumaier: 0.1 added ten times is 1
  let min = Infinity;
  let max = -Infinity;
  let h = 0;
  for (let r = 1; r < rowCount; r++) {
    while (h < hidden.length && hidden[h][1] <= r) h++;
    if (h < hidden.length && hidden[h][0] <= r) {
      facts.shownOnly = true;
      continue;
    }
    facts.rows++;
    const text = rows[r][col] ?? '';
    if (text.trim() === '') {
      facts.empty++;
      continue;
    }
    facts.filled++;
    unique.add(text);
    const n = csvNumber(text, delimiter);
    if (n === undefined) continue;
    facts.numbers++;
    const t = sum + n;
    lost += Math.abs(sum) >= Math.abs(n) ? sum - t + n : n - t + sum;
    sum = t;
    if (n < min) min = n;
    if (n > max) max = n;
  }
  facts.unique = unique.size;
  if (facts.numbers) Object.assign(facts, { sum: sum + lost, avg: (sum + lost) / facts.numbers, min, max });
  return facts;
}

// ----- save as -----

/**
 * The number a workbook gets for a field, with the format that shows it as the file does; undefined = it stays text:
 * numbers with zeros in front or a plus sign (codes, telephone numbers), more digits than Excel keeps (15), exponents.
 */
export function csvExcelNumber(text: string, delimiter: string): { v: number; fmt: string } | undefined {
  const v = csvNumber(text, delimiter);
  const t = text.trim();
  if (v === undefined || !/^-?\d/.test(t) || /^-?0\d/.test(t) || /e/i.test(t)) return undefined;
  if ((t.match(/\d/g)?.length ?? 0) > 15) return undefined;
  const comma = delimiter === ';';
  const at = comma ? t.lastIndexOf(',') : t.lastIndexOf('.');
  const decimals = at < 0 ? '' : `.${'0'.repeat((/^\d*/.exec(t.slice(at + 1)) as RegExpExecArray)[0].length)}`;
  const dec = decimals === '.' ? '' : decimals;
  if (t.endsWith('%')) return { v: Number(v.toPrecision(15)), fmt: `0${dec}%` };
  if (t.includes(comma ? '.' : ',')) return { v, fmt: `#,##0${dec}` };
  return { v, fmt: dec.endsWith('0') && /0$/.test(t) && dec ? `0${dec}` : '' };
}

const XML_BAD = /[\u0000-\u0008\u000b\u000c\u000e-\u001f\ufffe\uffff]|[\ud800-\udbff](?![\udc00-\udfff])|(?<![\ud800-\udbff])[\udc00-\udfff]/g;
/** A control character becomes Excel's own escape (_x000B_), which it reads back as the character. */
const xmlText = (s: string): string => s.replace(XML_BAD, (ch) => (ch < ' ' ? `_x${ch.charCodeAt(0).toString(16).toUpperCase().padStart(4, '0')}_` : '\ufffd')).replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;').replace(/"/g, '&quot;');

/** "A", "Z", "AA". */
function colName(c: number): string {
  let s = '';
  for (let n = c + 1; n > 0; n = Math.floor((n - 1) / 26)) s = String.fromCharCode(65 + ((n - 1) % 26)) + s;
  return s;
}

const XL_ROWS = 1048576;
const XL_COLS = 16384;
const XL_TEXT = 32767;

/** The records as a workbook with one sheet. Text stays text (also `=1+1`), only plain numbers become numbers. */
async function toXlsx(rows: readonly (readonly string[])[], rowCount: number, delimiter: string, sheetName: string, pause: Pause): Promise<Uint8Array> {
  const n = (x: number): string => x.toLocaleString('en-US');
  if (rowCount > XL_ROWS) throw new CsvExportError(`An Excel sheet has at most ${n(XL_ROWS)} rows; this file has ${n(rowCount)}.`);
  const formats = new Map<string, number>([['', 0]]);
  const encoder = new TextEncoder();
  const parts: Uint8Array[] = [];
  let out = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><sheetData>';
  const flush = (): void => {
    parts.push(encoder.encode(out));
    out = '';
  };
  for (let r = 0; r < rowCount; r++) {
    const row = rows[r];
    if (row.length > XL_COLS && row.slice(XL_COLS).some((v) => v !== '')) throw new CsvExportError(`An Excel sheet has at most ${n(XL_COLS)} columns; row ${n(r + 1)} has ${n(row.length)}.`);
    let cells = '';
    for (let c = 0; c < row.length; c++) {
      const v = row[c];
      if (v === '' || v === undefined) continue;
      if (v.length > XL_TEXT) throw new CsvExportError(`An Excel cell holds at most ${n(XL_TEXT)} characters; ${colName(c)}${r + 1} has ${n(v.length)}.`);
      const num = r === 0 ? undefined : csvExcelNumber(v, delimiter);
      if (num) {
        let s = formats.get(num.fmt);
        if (s === undefined) formats.set(num.fmt, (s = formats.size));
        cells += `<c r="${colName(c)}${r + 1}"${s ? ` s="${s + 1}"` : ''}><v>${num.v}</v></c>`;
      } else {
        // a line break shows only in a cell that wraps; _x000D_ in the text would be read as an escape
        const text = xmlText(v.replace(/\r\n?/g, '\n').replace(/_(?=x[0-9A-Fa-f]{4}_)/g, '_x005F_'));
        cells += `<c r="${colName(c)}${r + 1}"${/[\r\n]/.test(v) ? ' s="1"' : ''} t="inlineStr"><is><t xml:space="preserve">${text}</t></is></c>`;
      }
    }
    if (cells) out += `<row r="${r + 1}">${cells}</row>`;
    if (out.length > 1 << 20) flush();
    if (r % PAUSE_ROWS === PAUSE_ROWS - 1) await pause();
  }
  out += '</sheetData></worksheet>';
  flush();
  const codes = [...formats.keys()].slice(1);
  const styles =
    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">' +
    (codes.length ? `<numFmts count="${codes.length}">${codes.map((f, i) => `<numFmt numFmtId="${164 + i}" formatCode="${xmlText(f)}"/>`).join('')}</numFmts>` : '') +
    '<fonts count="1"><font><sz val="11"/><name val="Calibri"/><family val="2"/></font></fonts>' +
    '<fills count="2"><fill><patternFill patternType="none"/></fill><fill><patternFill patternType="gray125"/></fill></fills>' +
    '<borders count="1"><border><left/><right/><top/><bottom/><diagonal/></border></borders>' +
    '<cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs>' +
    `<cellXfs count="${codes.length + 2}"><xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/>` +
    '<xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0" applyAlignment="1"><alignment wrapText="1"/></xf>' +
    codes.map((_, i) => `<xf numFmtId="${164 + i}" fontId="0" fillId="0" borderId="0" xfId="0" applyNumberFormat="1"/>`).join('') +
    '</cellXfs><cellStyles count="1"><cellStyle name="Normal" xfId="0" builtinId="0"/></cellStyles></styleSheet>';
  // Excel's rules for a sheet name; the caller gives a name of at most 31 characters
  const bare = sheetName.replace(/[\\/?*[\]:\u0000-\u001f]/g, ' ').replace(/^'+|'+$/g, '').trim() || 'Sheet1';
  const name = xmlText(/^history$/i.test(bare) ? `${bare} 1` : bare); // Excel keeps "History" for itself
  const zip = new JSZip();
  zip.file(
    '[Content_Types].xml',
    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/><Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/><Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/></Types>',
  );
  zip.file('_rels/.rels', '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/></Relationships>');
  zip.file('xl/workbook.xml', `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><sheets><sheet name="${name}" sheetId="1" r:id="rId1"/></sheets></workbook>`);
  zip.file('xl/_rels/workbook.xml.rels', '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/><Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/></Relationships>');
  zip.file('xl/worksheets/sheet1.xml', joinBytes(parts));
  zip.file('xl/styles.xml', styles);
  return zip.generateAsync({ type: 'uint8array', compression: 'DEFLATE', compressionOptions: { level: 6 } });
}

function joinBytes(parts: readonly Uint8Array[]): Uint8Array {
  const out = new Uint8Array(parts.reduce((n, p) => n + p.length, 0));
  let at = 0;
  for (const p of parts) {
    out.set(p, at);
    at += p.length;
  }
  return out;
}

/** The widest record of the table and, per column, whether every value is a plain number (then it is written as one). */
async function csvColumns(rows: readonly (readonly string[])[], rowCount: number, delimiter: string, pause: Pause): Promise<{ numeric: boolean[] }> {
  const numeric: boolean[] = [];
  const filled: boolean[] = [];
  for (let r = 0; r < rowCount; r++) {
    const row = rows[r];
    while (numeric.length < row.length) {
      numeric.push(true);
      filled.push(false);
    }
    if (r === 0) continue;
    for (let c = 0; c < row.length; c++) {
      if (!numeric[c] || row[c].trim() === '') continue;
      filled[c] = true;
      if (!plainNumber(row[c], delimiter)) numeric[c] = false;
    }
    if (r % PAUSE_ROWS === 0) await pause();
  }
  return { numeric: numeric.map((yes, c) => yes && filled[c]) };
}

/** A number without a percent sign or grouping, as JSON writes it; undefined = text. */
function plainNumber(text: string, delimiter: string): string | undefined {
  if (/%/.test(text) || text.includes(delimiter === ';' ? '.' : ',')) return undefined;
  const n = csvExcelNumber(text, delimiter);
  return n && String(n.v);
}

/** One object per row, named by row 1. A column that holds only numbers gives numbers (empty = null), others text. */
async function toJson(rows: readonly (readonly string[])[], rowCount: number, delimiter: string, pause: Pause): Promise<Uint8Array> {
  const { numeric } = await csvColumns(rows, rowCount, delimiter, pause);
  const used = new Set<string>();
  const names = numeric.map((_, c) => {
    const base = (rows[0]?.[c] ?? '').trim() || `Column ${colName(c)}`;
    let name = base;
    for (let k = 2; used.has(name); k++) name = `${base} (${k})`;
    used.add(name);
    return JSON.stringify(name);
  });
  const w = new Chunks();
  w.add('[');
  let first = true;
  for (let r = 1; r < rowCount; r++) {
    const row = rows[r];
    if (row.every((v) => v.trim() === '')) continue;
    w.add(first ? '\n  {' : ',\n  {');
    first = false;
    for (let c = 0; c < names.length; c++) {
      const v = row[c] ?? '';
      w.add(`${c ? ', ' : ' '}${names[c]}: ${numeric[c] ? (plainNumber(v, delimiter) ?? 'null') : JSON.stringify(v)}`);
    }
    w.add(' }');
    if (r % PAUSE_ROWS === 0) await pause();
  }
  w.add(first ? ']\n' : '\n]\n');
  return w.bytes();
}

/** Text -> bytes in parts: one string of a big table could be longer than JavaScript allows. */
class Chunks {
  private readonly parts: Uint8Array[] = [];
  private text = '';
  private size = 0;
  add(s: string): void {
    this.text += s;
    if (this.text.length > 1 << 20) this.flush();
  }
  bytes(): Uint8Array {
    this.flush();
    return joinBytes(this.parts);
  }
  private flush(): void {
    const part = new TextEncoder().encode(this.text);
    this.text = '';
    this.parts.push(part);
    if ((this.size += part.length) > 256 * 1024 * 1024) throw new CsvExportError('The result would be larger than 256 MB.');
  }
}

/** A value as the text of a Markdown table cell: it reads the same, whatever marks it holds. */
function mdCell(v: string): string {
  let t = v.trim().replace(/[\\`*[\]<>|~]/g, '\\$&');
  t = t.replace(/(^|[^\p{L}\p{N}])_|_(?=$|[^\p{L}\p{N}])/gu, '$1\\_');
  t = t.replace(/&(?=#?\w+;)/g, '\\&');
  if (t.split('$').length > 2) t = t.replace(/\$/g, '\\$');
  return t.replace(/\r\n?|\n/g, '<br>');
}

/** A GitHub table; columns of numbers are aligned right. */
async function toMarkdown(rows: readonly (readonly string[])[], rowCount: number, delimiter: string, pause: Pause): Promise<Uint8Array> {
  const { numeric } = await csvColumns(rows, rowCount, delimiter, pause);
  const w = new Chunks();
  const line = (row: readonly string[]): void => {
    for (let c = 0; c < numeric.length; c++) w.add(`| ${mdCell(row[c] ?? '')} `);
    w.add('|\n');
  };
  line(rows[0] ?? ['']);
  w.add(`${numeric.map((yes) => (yes ? '| ---: ' : '| --- ')).join('')}|\n`);
  for (let r = 1; r < rowCount; r++) {
    line(rows[r]);
    if (r % PAUSE_ROWS === 0) await pause();
  }
  return w.bytes();
}

/** The table in another format. Throws CsvExportError with the reason when the format cannot hold it. */
export async function exportCsv(format: CsvExportFormat, rows: readonly (readonly string[])[], rowCount: number, delimiter: string, sheetName: string, pause: Pause = () => Promise.resolve()): Promise<Uint8Array> {
  if (rows.length === 0 || rows.slice(0, rowCount).every((row) => row.every((v) => v === ''))) throw new CsvExportError('The file has no values.');
  const count = Math.min(rowCount, rows.length);
  if (format === 'xlsx') return toXlsx(rows, count, delimiter, sheetName, pause);
  return format === 'json' ? toJson(rows, count, delimiter, pause) : toMarkdown(rows, count, delimiter, pause);
}
