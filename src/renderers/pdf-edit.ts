// The edit engine of PDF files (0.2.5): fills in forms, adds and changes comments (highlight, underline, text, drawing, picture, note)
// and changes the pages. Pure module (no `vscode` import); see engine.ts for the contract with the host.
//
// The file is never written again: an edit puts new versions of the objects it touches after the old bytes (an "incremental
// update"), so everything FileStudio does not understand stays as it is. The state is the file plus a map of new objects;
// undo puts the old objects back, and a build writes only objects that differ from the file and are still in use.
//
// Not in pdf.ts: that file is part of the webview bundle, and this one needs node:zlib.

import { createHash } from 'node:crypto';
import { userInfo } from 'node:os';
import { deflateSync, inflateSync } from 'node:zlib';
import { type EditEngine, type EngineBuild, type EngineContext, EngineRefusal, type EngineRunOptions, type EngineSnapshot, type EngineStep } from './engine';
import { CP1252, PDF_TEXT_LINE, pdfLinkAddress } from './pdf';

// ===== PDF OBJECTS =====

class Name {
  constructor(readonly name: string) {}
}
class Ref {
  constructor(
    readonly num: number,
    readonly gen: number,
  ) {}
}
/** A string: its bytes as Latin-1 text. */
class Str {
  constructor(readonly bytes: string) {}
}
/** A dictionary. `src` keeps the source text of values that nobody replaced, so writing it again changes nothing else. */
class Dict {
  constructor(
    readonly map: Map<string, Obj> = new Map(),
    private readonly src: Map<string, string> = new Map(),
  ) {}
  /** The raw value (a Ref stays a Ref). */
  raw(key: string): Obj | undefined {
    return this.map.get(key);
  }
  has(key: string): boolean {
    return this.map.has(key);
  }
  source(key: string): string | undefined {
    return this.src.get(key);
  }
  put(key: string, value: Obj, source?: string): void {
    this.map.set(key, value);
    if (source === undefined) this.src.delete(key);
    else this.src.set(key, source);
  }
  /** A changed copy (`undefined` removes a key). Objects are never changed in place: undo and snapshots share them. */
  with(changes: Record<string, Obj | undefined>): Dict {
    const next = new Dict(new Map(this.map), new Map(this.src));
    for (const [key, value] of Object.entries(changes)) {
      next.src.delete(key);
      if (value === undefined) next.map.delete(key);
      else next.map.set(key, value);
    }
    return next;
  }
}
/** `data` is what stands in the file (still packed by /Filter). */
class Stream {
  constructor(
    readonly dict: Dict,
    readonly data: Uint8Array,
  ) {}
}
type Obj = null | boolean | number | Name | Ref | Str | Dict | Stream | Obj[];

const name = (text: string): Name => new Name(text);
const dict = (entries: Record<string, Obj | undefined>): Dict => new Dict().with(entries);
const refOf = (num: number, gen = 0): Ref => new Ref(num, gen);
const latin1 = (text: string): Buffer => Buffer.from(text, 'latin1');

/** The user text for a file whose structure does not fit together: pdf.js can guess and show it, a change could lose something. */
const DAMAGED = 'This PDF has small errors in its structure. FileStudio can show it, but editing it is not safe.';
class Damaged extends EngineRefusal {
  constructor(readonly detail: string) {
    super('blocked', DAMAGED);
  }
}

// ----- reading -----

const MAX_DEPTH = 100;
/** Largest object number a PDF can have (limit of Acrobat and pdf.js). */
const MAX_OBJECTS = 8_388_607;
const MAX_UNPACKED = 256 * 1024 * 1024;
/** Comments and form boxes of all pages together: far above real files, but few enough to read in a moment. */
const MAX_ANNOTS = 300_000;

const isSpace = (c: number): boolean => c === 32 || c === 10 || c === 13 || c === 9 || c === 12 || c === 0;
/** ( ) < > [ ] { } / % */
const isDelimiter = (c: number): boolean =>
  c === 40 || c === 41 || c === 60 || c === 62 || c === 91 || c === 93 || c === 123 || c === 125 || c === 47 || c === 37;
const hexValue = (c: number): number => (c >= 48 && c <= 57 ? c - 48 : c >= 65 && c <= 70 ? c - 55 : c >= 97 && c <= 102 ? c - 87 : -1);

class Reader {
  constructor(
    readonly buf: Buffer,
    public pos = 0,
    readonly end = buf.length,
  ) {}

  skipSpace(): void {
    while (this.pos < this.end) {
      const c = this.buf[this.pos];
      if (isSpace(c)) this.pos++;
      else if (c === 37) while (this.pos < this.end && this.buf[this.pos] !== 10 && this.buf[this.pos] !== 13) this.pos++;
      else return;
    }
  }

  /** The next run of letters and digits (a keyword or a number). */
  word(): string {
    this.skipSpace();
    const from = this.pos;
    while (this.pos < this.end && !isSpace(this.buf[this.pos]) && !isDelimiter(this.buf[this.pos])) this.pos++;
    return this.buf.toString('latin1', from, this.pos);
  }

  expect(word: string): void {
    if (this.word() !== word) throw new Damaged(`"${word}" expected before byte ${this.pos}`);
  }

  integer(): number {
    const word = this.word();
    if (!/^\+?\d{1,15}$/.test(word)) throw new Damaged(`a number expected before byte ${this.pos}`);
    return Number(word);
  }

  value(depth = 0): Obj {
    if (depth > MAX_DEPTH) throw new Damaged('nested too deeply');
    this.skipSpace();
    const { buf } = this;
    if (this.pos >= this.end) throw new Damaged('unexpected end');
    switch (buf[this.pos]) {
      case 47:
        this.pos++;
        return new Name(this.nameText());
      case 40:
        return new Str(this.literal());
      case 91: {
        this.pos++;
        const items: Obj[] = [];
        for (;;) {
          this.skipSpace();
          if (buf[this.pos] === 93) break;
          items.push(this.value(depth + 1));
        }
        this.pos++;
        return items;
      }
      case 60:
        return buf[this.pos + 1] === 60 ? this.dictionary(depth) : new Str(this.hex());
    }
    const at = this.pos;
    const word = this.word();
    if (word === 'true') return true;
    if (word === 'false') return false;
    if (word === 'null') return null;
    if (/^\d{1,10}$/.test(word)) {
      // "12 0 R" is a reference; anything else after the number belongs to the next value.
      const back = this.pos;
      const m = /^[\s\0]+(\d{1,5})[\s\0]+R(?![^\s\0()<>[\]{}/%])/.exec(buf.toString('latin1', back, Math.min(this.end, back + 40)));
      if (m) {
        this.pos = back + m[0].length;
        return new Ref(Number(word), Number(m[1]));
      }
      return Number(word);
    }
    // Some programs write "--5" or "1.-2": what pdf.js guesses for them is not certain, so such a file is not edited.
    if (/^[+-]?(?:\d+\.?\d*|\.\d+)$/.test(word)) return Number(word);
    throw new Damaged(`unknown word at byte ${at}`);
  }

  private nameText(): string {
    const word = this.nameWord();
    return word.includes('#') ? word.replace(/#([0-9a-fA-F]{2})/g, (_, hex: string) => String.fromCharCode(parseInt(hex, 16))) : word;
  }

  private nameWord(): string {
    const from = this.pos;
    while (this.pos < this.end && !isSpace(this.buf[this.pos]) && !isDelimiter(this.buf[this.pos])) this.pos++;
    return this.buf.toString('latin1', from, this.pos);
  }

  private literal(): string {
    const { buf } = this;
    const out: number[] = [];
    let level = 0;
    for (;;) {
      if (this.pos >= this.end) throw new Damaged('a string without an end');
      let c = buf[this.pos++];
      if (c === 40) {
        if (level++ === 0) continue;
      } else if (c === 41) {
        if (--level === 0) break;
      } else if (c === 13) {
        if (buf[this.pos] === 10) this.pos++;
        c = 10;
      } else if (c === 92) {
        c = buf[this.pos++];
        const plain = 'nrtbf'.indexOf(String.fromCharCode(c));
        if (plain >= 0) c = [10, 13, 9, 8, 12][plain];
        else if (c >= 48 && c <= 55) {
          let code = c - 48;
          for (let i = 0; i < 2 && buf[this.pos] >= 48 && buf[this.pos] <= 55; i++) code = code * 8 + buf[this.pos++] - 48;
          c = code & 255;
        } else if (c === 13 || c === 10) {
          if (c === 13 && buf[this.pos] === 10) this.pos++;
          continue;
        }
      }
      out.push(c);
    }
    let text = '';
    for (let i = 0; i < out.length; i += 8192) text += String.fromCharCode(...out.slice(i, i + 8192));
    return text;
  }

  private hex(): string {
    this.pos++;
    let text = '';
    let high = -1;
    for (;;) {
      if (this.pos >= this.end) throw new Damaged('a string without an end');
      const c = this.buf[this.pos++];
      if (c === 62) break;
      const digit = hexValue(c);
      if (digit < 0) {
        if (isSpace(c)) continue;
        throw new Damaged('a wrong character in a hexadecimal string');
      }
      if (high < 0) high = digit;
      else {
        text += String.fromCharCode(high * 16 + digit);
        high = -1;
      }
    }
    return high < 0 ? text : text + String.fromCharCode(high * 16);
  }

  private dictionary(depth: number): Dict {
    this.pos += 2;
    const out = new Dict();
    for (;;) {
      this.skipSpace();
      const c = this.buf[this.pos];
      if (c === 62 && this.buf[this.pos + 1] === 62) break;
      if (c !== 47) throw new Damaged(`a name expected at byte ${this.pos}`);
      this.pos++;
      const key = this.nameText();
      this.skipSpace();
      const from = this.pos;
      const value = this.value(depth + 1);
      out.put(key, value, this.buf.toString('latin1', from, this.pos));
    }
    this.pos += 2;
    return out;
  }
}

/** Unpacks FlateDecode data (with PNG predictors), or null when the stream uses another filter. */
function unpack(stream: Stream, resolve: (value: Obj | undefined) => Obj, limit = MAX_UNPACKED): Buffer | null {
  const single = (value: Obj): Obj => (Array.isArray(value) && value.length < 2 ? (value.length ? resolve(value[0]) : null) : value);
  const filter = single(resolve(stream.dict.raw('Filter')));
  const data = Buffer.from(stream.data.buffer, stream.data.byteOffset, stream.data.byteLength);
  if (filter === null) return data;
  if (!(filter instanceof Name) || (filter.name !== 'FlateDecode' && filter.name !== 'Fl')) return null;
  let out: Buffer;
  try {
    out = inflateSync(data, { maxOutputLength: limit });
  } catch (err) {
    throw new Damaged(`packed data cannot be read: ${(err as Error).message}`);
  }
  const parms = single(resolve(stream.dict.raw('DecodeParms')));
  if (!(parms instanceof Dict)) return out;
  const num = (key: string, or: number): number => {
    const value = resolve(parms.raw(key));
    return typeof value === 'number' ? value : or;
  };
  const predictor = num('Predictor', 1);
  if (predictor < 2) return out;
  if (predictor < 10) return null;
  return unfilterPng(out, Math.ceil((num('Colors', 1) * num('BitsPerComponent', 8)) / 8), Math.ceil((num('Colors', 1) * num('BitsPerComponent', 8) * num('Columns', 1)) / 8));
}

/** Takes the PNG line filters off. `bpp` = bytes of one pixel, `row` = bytes of one line. */
function unfilterPng(data: Buffer, bpp: number, row: number): Buffer {
  if (!(bpp >= 1 && row >= 1 && row < MAX_UNPACKED)) throw new Damaged('wrong size of packed lines');
  const rows = Math.floor(data.length / (row + 1));
  const out = Buffer.alloc(rows * row);
  for (let y = 0; y < rows; y++) {
    const type = data[y * (row + 1)];
    const from = y * (row + 1) + 1;
    const to = y * row;
    for (let x = 0; x < row; x++) {
      const left = x >= bpp ? out[to + x - bpp] : 0;
      const up = y ? out[to + x - row] : 0;
      const corner = y && x >= bpp ? out[to + x - row - bpp] : 0;
      let add = 0;
      if (type === 1) add = left;
      else if (type === 2) add = up;
      else if (type === 3) add = (left + up) >> 1;
      else if (type === 4) {
        const p = left + up - corner;
        const [a, b, c] = [Math.abs(p - left), Math.abs(p - up), Math.abs(p - corner)];
        add = a <= b && a <= c ? left : b <= c ? up : corner;
      }
      out[to + x] = data[from + x] + add;
    }
  }
  return out;
}

/** Where an object stands: at a byte of the file, or in an object stream (`at` = its number, `gen` = the index there). */
interface XrefEntry {
  packed: boolean;
  at: number;
  gen: number;
}

/** A PDF file, read on demand. Strict: what does not fit together exactly is refused, not guessed. */
class PdfFile {
  readonly buf: Buffer;
  /** Byte of the %PDF- header: offsets in the file count from here. */
  readonly start: number;
  readonly entries = new Map<number, XrefEntry>();
  readonly trailer: Dict;
  /** The last cross-reference section is a stream (PDF 1.5+): an update must use the same kind. */
  readonly usesStream: boolean;
  readonly startXref: number;
  readonly encrypted: boolean;
  /** The first object number nobody uses. */
  readonly next: number;
  /** The highest object number a reference was seen to. A broken reference must not lead to an object that is added later. */
  highest = 0;
  /** It has links or bookmarks that give their page as a number (pinLinks). */
  numbered: boolean | undefined;
  private readonly cache = new Map<number, Obj>();
  private readonly packs = new Map<number, Map<number, Obj>>();
  /** Objects that are being read: one that needs itself to be read is damaged. */
  private readonly reading = new Set<number>();
  // What a small hostile file can still make this read, all parts together (the engine runs on the extension host).
  private rowsLeft: number;
  private unpackLeft = MAX_UNPACKED;
  private parseLeft: number;

  constructor(bytes: Uint8Array) {
    this.buf = Buffer.from(bytes.buffer, bytes.byteOffset, bytes.byteLength);
    this.parseLeft = this.buf.length * 4 + 1024;
    this.rowsLeft = Math.min(MAX_OBJECTS, 500_000 + this.buf.length); // (every object takes some bytes)
    this.start = this.buf.subarray(0, 1024).indexOf('%PDF-');
    if (this.start < 0) throw new Damaged('no %PDF header');
    const tail = this.buf.lastIndexOf('startxref');
    if (tail < 0 || tail < this.buf.length - 4096) throw new Damaged('no startxref at the end');
    this.startXref = new Reader(this.buf, tail + 9).integer();
    const sections: { trailer: Dict; stream: boolean }[] = [];
    const seen = new Set<number>();
    const queue = [this.startXref];
    while (queue.length) {
      const at = queue.shift()!;
      if (seen.has(at)) continue;
      seen.add(at);
      const section = this.readSection(at);
      sections.push(section);
      const prev = section.trailer.raw('Prev');
      if (typeof prev === 'number') queue.push(prev);
      else if (prev !== undefined) throw new Damaged('wrong /Prev');
    }
    this.trailer = sections[0].trailer;
    eachRef(this.trailer, (ref) => {
      if (ref.num > this.highest && ref.num <= MAX_OBJECTS) this.highest = ref.num;
    });
    this.usesStream = sections[0].stream;
    this.encrypted = sections.some((section) => section.trailer.has('Encrypt'));
    const size = this.trailer.raw('Size');
    let next = typeof size === 'number' ? size : 0;
    for (const num of this.entries.keys()) if (num >= next) next = num + 1;
    this.next = next;
    if (next > MAX_OBJECTS) throw new Damaged('too many objects');
  }

  private readSection(offset: number): { trailer: Dict; stream: boolean } {
    const reader = new Reader(this.buf, this.start + offset);
    if (offset >= this.buf.length) throw new Damaged('a cross-reference table outside the file');
    const at = reader.pos;
    if (reader.word() !== 'xref') {
      const { value } = this.readObject(at);
      if (!(value instanceof Stream) || !isName(value.dict.raw('Type'), 'XRef')) throw new Damaged('no cross-reference table where it should be');
      this.readXrefStream(value);
      return { trailer: value.dict, stream: true };
    }
    const free: number[] = [];
    for (;;) {
      const word = reader.word();
      if (word === 'trailer') break;
      if (!/^\d{1,10}$/.test(word)) throw new Damaged('wrong cross-reference table');
      let first = Number(word);
      const count = reader.integer();
      for (let i = 0; i < count; i++) {
        this.countRow();
        const at = reader.integer();
        const gen = reader.integer();
        const kind = reader.word();
        if (kind !== 'n' && kind !== 'f') throw new Damaged('wrong cross-reference table');
        // A known mistake of some programs: the table of all objects starts at 1 instead of 0.
        if (i === 0 && first === 1 && kind === 'f' && gen === 65535) first = 0;
        if (kind === 'n' && at > 0) this.addEntry(first + i, { packed: false, at, gen });
        else free.push(first + i);
      }
    }
    const trailer = reader.value();
    if (!(trailer instanceof Dict)) throw new Damaged('no trailer');
    // A hybrid file says "free" in this table for objects that only newer readers find, in a stream next to it.
    const hidden = trailer.raw('XRefStm');
    if (typeof hidden === 'number') {
      const { value } = this.readObject(this.start + hidden);
      if (!(value instanceof Stream)) throw new Damaged('wrong /XRefStm');
      this.readXrefStream(value);
    }
    for (const id of free) this.addEntry(id, null);
    return { trailer, stream: false };
  }

  private readXrefStream(stream: Stream): void {
    const widths = stream.dict.raw('W');
    const size = stream.dict.raw('Size');
    if (!Array.isArray(widths) || widths.length < 3 || typeof size !== 'number') throw new Damaged('wrong cross-reference stream');
    const w = widths.map((v) => (typeof v === 'number' && Number.isInteger(v) && v >= 0 && v <= 8 ? v : 99));
    if (w.includes(99)) throw new Damaged('wrong cross-reference stream');
    const index = stream.dict.raw('Index') ?? [0, size];
    if (!Array.isArray(index)) throw new Damaged('wrong cross-reference stream');
    const row = w.reduce((a, b) => a + b, 0);
    const data = row ? this.unpackPart(stream, (v) => v ?? null, (this.rowsLeft + 1) * (row + 1)) : null; // (+ 1: the filter byte of a line)
    if (!data) throw new Damaged('wrong cross-reference stream');
    let pos = 0;
    const field = (width: number, or: number): number => {
      if (!width) return or;
      let value = 0;
      for (let i = 0; i < width; i++) value = value * 256 + data[pos++];
      return value;
    };
    for (let i = 0; i + 1 < index.length; i += 2) {
      const [first, count] = [index[i], index[i + 1]];
      if (typeof first !== 'number' || typeof count !== 'number') throw new Damaged('wrong cross-reference stream');
      for (let k = 0; k < count; k++) {
        if (pos + row > data.length) return; // (pdf.js: a table that is shorter than it says)
        this.countRow();
        const from = pos;
        const kind = field(w[0], 1);
        const at = field(w[1], 0);
        const gen = field(w[2], 0);
        pos = from + row;
        this.addEntry(first + k, kind === 1 && at > 0 ? { packed: false, at, gen } : kind === 2 ? { packed: true, at, gen } : null);
      }
    }
  }

  private countRow(): void {
    if (--this.rowsLeft < 0) throw new Damaged('too many objects');
  }

  private unpackPart(stream: Stream, resolve: (value: Obj | undefined) => Obj, limit = this.unpackLeft): Buffer | null {
    const data = unpack(stream, resolve, Math.max(1, Math.min(limit, this.unpackLeft)));
    this.unpackLeft -= data?.length ?? 0;
    return data;
  }

  private readonly free = new Set<number>();
  private addEntry(num: number, entry: XrefEntry | null): void {
    if (num > MAX_OBJECTS) throw new Damaged('too many objects');
    if (this.entries.has(num) || this.free.has(num)) return; // a newer section already said where it is
    if (entry) this.entries.set(num, entry);
    else this.free.add(num);
  }

  /** The object that starts at this byte of the buffer. */
  private readObject(at: number): { num: number; gen: number; value: Obj } {
    const reader = new Reader(this.buf, at);
    const num = reader.integer();
    const gen = reader.integer();
    reader.expect('obj');
    const value = reader.value();
    this.parseLeft -= reader.pos - at;
    if (this.parseLeft < 0) throw new Damaged('objects inside each other');
    if (!(value instanceof Dict)) return { num, gen, value };
    const after = reader.pos;
    if (reader.word() !== 'stream') {
      reader.pos = after;
      return { num, gen, value };
    }
    let from = reader.pos;
    if (this.buf[from] === 13) from++;
    if (this.buf[from] === 10) from++;
    const rawLength = value.raw('Length');
    const length = rawLength instanceof Ref ? this.get(rawLength.num) : rawLength;
    if (typeof length === 'number' && length >= 0 && from + length <= this.buf.length) {
      const end = new Reader(this.buf, from + length);
      if (end.word() === 'endstream') return { num, gen, value: new Stream(value, this.buf.subarray(from, from + length)) };
    }
    throw new Damaged(`object ${num}: wrong length of its data`);
  }

  get(num: number): Obj {
    const known = this.cache.get(num);
    if (known !== undefined) return known;
    const entry = this.entries.get(num);
    let value: Obj = null;
    // (one object needs at most a few others to be read: the length of its data, the packed object it is in)
    if (this.reading.has(num) || this.reading.size > 20) throw new Damaged(`object ${num} needs itself to be read`);
    this.reading.add(num);
    try {
      if (entry && !entry.packed) {
        const found = this.readObject(this.start + entry.at);
        if (found.num !== num || found.gen !== entry.gen) throw new Damaged(`object ${num} is not where the table says`);
        value = found.value;
      } else if (entry) {
        value = this.pack(entry.at).get(num) ?? null;
      }
    } finally {
      this.reading.delete(num);
    }
    eachRef(value, (ref) => {
      if (ref.num > this.highest && ref.num <= MAX_OBJECTS) this.highest = ref.num;
    });
    this.cache.set(num, value);
    return value;
  }

  gen(num: number): number {
    const entry = this.entries.get(num);
    return entry && !entry.packed ? entry.gen : 0;
  }

  /** The objects of an object stream. */
  private pack(num: number): Map<number, Obj> {
    const known = this.packs.get(num);
    if (known) return known;
    const entry = this.entries.get(num);
    if (!entry || entry.packed) throw new Damaged(`no object stream ${num}`);
    const stream = this.get(num);
    const data = stream instanceof Stream ? this.unpackPart(stream, (v) => (v instanceof Ref ? this.get(v.num) : (v ?? null))) : null;
    if (!(stream instanceof Stream) || !data) throw new Damaged(`object stream ${num} cannot be read`);
    const count = this.number(stream.dict.raw('N'));
    const first = this.number(stream.dict.raw('First'));
    const head = new Reader(data);
    const out = new Map<number, Obj>();
    let parsed = 0;
    for (let i = 0; i < count; i++) {
      const id = head.integer();
      const at = head.integer();
      const own = this.entries.get(id);
      // An object that moved to another place since is not read from here.
      if (!own?.packed || own.at !== num) continue;
      const reader = new Reader(data, first + at);
      out.set(id, reader.value());
      parsed += reader.pos - first - at;
      if (parsed > data.length) throw new Damaged('objects inside each other');
    }
    this.packs.set(num, out);
    return out;
  }

  private number(value: Obj | undefined): number {
    const found = value instanceof Ref ? this.get(value.num) : value;
    if (typeof found !== 'number') throw new Damaged('a number is missing');
    return found;
  }
}

const isName = (value: Obj | undefined, text: string): boolean => value instanceof Name && value.name === text;

// ----- writing -----

/** A number for a drawing: at most 5 decimals (0.00001 pt is far below what a printer can show). */
function num(value: number): string {
  if (Number.isInteger(value)) return Math.abs(value) < 1e15 ? String(value) : value.toFixed(0);
  const text = value.toFixed(5).replace(/\.?0+$/, '');
  return text === '-0' ? '0' : text;
}

/** A number of an object with all its digits; PDF knows no exponents. */
const numberSource = (value: number): string => {
  const text = String(value);
  return text.includes('e') ? value.toFixed(20).replace(/\.?0+$/, '') : text;
};

const nameSource = (text: string): string => `/${text.replace(/[^!-~]|[#()<>[\]{}/%]/g, (c) => `#${c.charCodeAt(0).toString(16).padStart(2, '0')}`)}`;
const stringSource = (bytes: string): string => `(${bytes.replace(/[\\()\r\n]/g, (c) => (c === '\r' ? '\\r' : c === '\n' ? '\\n' : `\\${c}`))})`;

/** Calls `ref` for every reference in the value that is written; the number it gives back is used. */
function source(value: Obj, ref: (ref: Ref) => Ref = (r) => r, keepSource = true): string {
  if (value === null) return 'null';
  if (typeof value === 'boolean') return String(value);
  if (typeof value === 'number') return numberSource(value);
  if (value instanceof Name) return nameSource(value.name);
  if (value instanceof Str) return stringSource(value.bytes);
  if (value instanceof Ref) {
    const to = ref(value);
    return `${to.num} ${to.gen} R`;
  }
  if (Array.isArray(value)) return `[${value.map((item) => source(item, ref, keepSource)).join(' ')}]`;
  if (value instanceof Stream) throw new Error('a stream inside another object');
  const parts: string[] = [];
  for (const [key, item] of value.map) parts.push(`${nameSource(key)} ${(keepSource && value.source(key)) || source(item, ref, keepSource)}`);
  return `<< ${parts.join(' ')} >>`;
}

/** The text between "obj" and "endobj" as bytes. */
function objectBytes(value: Obj, ref?: (ref: Ref) => Ref, keepSource = true): Buffer {
  if (!(value instanceof Stream)) return latin1(source(value, ref, keepSource));
  const head = source(value.dict.with({ Length: value.data.length }), ref, keepSource);
  return Buffer.concat([latin1(`${head}\nstream\n`), value.data, latin1('\nendstream')]);
}

const makeStream = (entries: Record<string, Obj | undefined>, data: Uint8Array | string): Stream => {
  const packed = deflateSync(typeof data === 'string' ? latin1(data) : data);
  return new Stream(dict({ ...entries, Filter: name('FlateDecode'), Length: packed.length }), packed);
};

function eachRef(value: Obj | undefined, visit: (ref: Ref) => void): void {
  if (value instanceof Ref) visit(value);
  else if (Array.isArray(value)) for (const item of value) eachRef(item, visit);
  else if (value instanceof Dict) for (const item of value.map.values()) eachRef(item, visit);
  else if (value instanceof Stream) eachRef(value.dict, visit);
}

/** Objects and their cross-reference section, as they are put after `at` bytes. */
function writeObjects(objects: [num: number, gen: number, body: Buffer][], at: number, trailer: Record<string, Obj | undefined>, asStream: boolean, next: number): Buffer {
  const out: Buffer[] = [];
  let pos = at;
  const push = (part: Buffer): void => {
    out.push(part);
    pos += part.length;
  };
  const rows: [num: number, at: number, gen: number][] = [];
  objects.sort((a, b) => a[0] - b[0]);
  for (const [id, gen, body] of objects) {
    rows.push([id, pos, gen]);
    push(Buffer.concat([latin1(`${id} ${gen} obj\n`), body, latin1('\nendobj\n')]));
  }
  const startXref = pos;
  if (asStream) rows.push([next, pos, 0]);
  else if (!trailer.Prev) rows.unshift([0, 0, 65535]);
  const runs: [number, typeof rows][] = [];
  for (const row of rows) {
    const last = runs.at(-1);
    if (last && row[0] === last[0] + last[1].length) last[1].push(row);
    else runs.push([row[0], [row]]);
  }
  if (asStream) {
    const data = Buffer.alloc(rows.length * 8);
    rows.forEach(([, offset, gen], i) => {
      data[i * 8] = 1;
      data.writeUIntBE(offset, i * 8 + 1, 5);
      data.writeUInt16BE(gen, i * 8 + 6);
    });
    const index = runs.flatMap(([first, items]) => [first, items.length]);
    const table = makeStream({ Type: name('XRef'), W: [1, 5, 2], Index: index, ...trailer, Size: next + 1 }, data);
    push(Buffer.concat([latin1(`${next} 0 obj\n`), objectBytes(table), latin1('\nendobj\n')]));
  } else {
    const pad = (value: number, width: number): string => String(value).padStart(width, '0');
    let text = 'xref\n';
    for (const [first, items] of runs) {
      text += `${first} ${items.length}\n`;
      for (const [id, offset, gen] of items) text += `${pad(offset, 10)} ${pad(gen, 5)} ${id === 0 ? 'f' : 'n'} \n`;
    }
    push(latin1(`${text}trailer\n${source(dict({ ...trailer, Size: next }))}\n`));
  }
  push(latin1(`startxref\n${startXref}\n%%EOF\n`));
  return Buffer.concat(out);
}

// ----- text -----

/** Unicode of the bytes 0x18-0x1F and 0x80-0xA0 of PDFDocEncoding; the others are the same as in Latin-1. */
const PDF_DOC_LOW = '\u02d8\u02c7\u02c6\u02d9\u02dd\u02db\u02da\u02dc';
const PDF_DOC_HIGH = '\u2022\u2020\u2021\u2026\u2014\u2013\u0192\u2044\u2039\u203a\u2212\u2030\u201e\u201c\u201d\u2018\u2019\u201a\u2122\ufb01\ufb02\u0141\u0152\u0160\u0178\u017d\u0131\u0142\u0153\u0161\u017e\ufffd\u20ac';

function decodeText(value: Obj | undefined): string {
  if (!(value instanceof Str)) return '';
  const { bytes } = value;
  if (bytes.startsWith('\xfe\xff') || bytes.startsWith('\xff\xfe')) {
    const data = latin1(bytes.slice(2, 2 + ((bytes.length - 2) & ~1)));
    return (bytes[0] === '\xfe' ? data.swap16() : data).toString('utf16le').replace(/\u001b[^\u001b]*\u001b/g, '');
  }
  if (bytes.startsWith('\xef\xbb\xbf')) return latin1(bytes.slice(3)).toString('utf8');
  return bytes.replace(/[\x18-\x1f\x80-\xa0]/g, (c) => {
    const code = c.charCodeAt(0);
    return code < 32 ? PDF_DOC_LOW[code - 24] : PDF_DOC_HIGH[code - 128];
  });
}

const encodeText = (text: string): Str =>
  /^[\t\n\r\x20-\x7e]*$/.test(text) ? new Str(text) : new Str(`\xfe\xff${Buffer.from(text, 'utf16le').swap16().toString('latin1')}`);

// ===== FONTS =====

/** Glyph names of the bytes 32-255 of WinAnsiEncoding (Windows-1252). */
const GLYPH_NAMES =
  'space exclam quotedbl numbersign dollar percent ampersand quotesingle parenleft parenright asterisk plus comma hyphen ' +
  'period slash zero one two three four five six seven eight nine colon semicolon less equal greater question at A B C D ' +
  'E F G H I J K L M N O P Q R S T U V W X Y Z bracketleft backslash bracketright asciicircum underscore grave a b c d e ' +
  'f g h i j k l m n o p q r s t u v w x y z braceleft bar braceright asciitilde bullet Euro bullet quotesinglbase ' +
  'florin quotedblbase ellipsis dagger daggerdbl circumflex perthousand Scaron guilsinglleft OE bullet Zcaron bullet ' +
  'bullet quoteleft quoteright quotedblleft quotedblright bullet endash emdash tilde trademark scaron guilsinglright oe ' +
  'bullet zcaron Ydieresis space exclamdown cent sterling currency yen brokenbar section dieresis copyright ordfeminine ' +
  'guillemotleft logicalnot hyphen registered macron degree plusminus twosuperior threesuperior acute mu paragraph ' +
  'periodcentered cedilla onesuperior ordmasculine guillemotright onequarter onehalf threequarters questiondown Agrave ' +
  'Aacute Acircumflex Atilde Adieresis Aring AE Ccedilla Egrave Eacute Ecircumflex Edieresis Igrave Iacute Icircumflex ' +
  'Idieresis Eth Ntilde Ograve Oacute Ocircumflex Otilde Odieresis multiply Oslash Ugrave Uacute Ucircumflex Udieresis ' +
  'Yacute Thorn germandbls agrave aacute acircumflex atilde adieresis aring ae ccedilla egrave eacute ecircumflex ' +
  'edieresis igrave iacute icircumflex idieresis eth ntilde ograve oacute ocircumflex otilde odieresis divide oslash ' +
  'ugrave uacute ucircumflex udieresis yacute thorn ydieresis';

/** Widths (1/1000 of the size) of the bytes 32-255 of the standard fonts: facts from Adobe's font metric files. */
const STANDARD_WIDTHS: Record<string, string> = {
  'Helvetica':
    '278 278 355 556 556 889 667 191 333 333 389 584 278 333 278 278 556 556 556 556 556 556 556 556 556 556 278 278 584 ' +
    '584 584 556 1015 667 667 722 722 667 611 778 722 278 500 667 556 833 722 778 667 778 722 667 611 722 667 944 667 667 ' +
    '611 278 278 278 469 556 333 556 556 500 556 556 278 556 556 222 222 500 222 833 556 556 556 556 333 500 278 556 500 ' +
    '722 500 500 500 334 260 334 584 350 556 350 222 556 333 1000 556 556 333 1000 667 333 1000 350 611 350 350 222 222 ' +
    '333 333 350 556 1000 333 1000 500 333 944 350 500 667 278 333 556 556 556 556 260 556 333 737 370 556 584 333 737 333 ' +
    '400 584 333 333 333 556 537 278 333 333 365 556 834 834 834 611 667 667 667 667 667 667 1000 722 667 667 667 667 278 ' +
    '278 278 278 722 722 778 778 778 778 778 584 778 722 722 722 722 667 667 611 556 556 556 556 556 556 889 500 556 556 ' +
    '556 556 278 278 278 278 556 556 556 556 556 556 556 584 611 556 556 556 556 500 556 500',
  'Helvetica-Bold':
    '278 333 474 556 556 889 722 238 333 333 389 584 278 333 278 278 556 556 556 556 556 556 556 556 556 556 333 333 584 ' +
    '584 584 611 975 722 722 722 722 667 611 778 722 278 556 722 611 833 722 778 667 778 722 667 611 722 667 944 667 667 ' +
    '611 333 278 333 584 556 333 556 611 556 611 556 333 611 611 278 278 556 278 889 611 611 611 611 389 556 333 611 556 ' +
    '778 556 556 500 389 280 389 584 350 556 350 278 556 500 1000 556 556 333 1000 667 333 1000 350 611 350 350 278 278 ' +
    '500 500 350 556 1000 333 1000 556 333 944 350 500 667 278 333 556 556 556 556 280 556 333 737 370 556 584 333 737 333 ' +
    '400 584 333 333 333 611 556 278 333 333 365 556 834 834 834 611 722 722 722 722 722 722 1000 722 667 667 667 667 278 ' +
    '278 278 278 722 722 778 778 778 778 778 584 778 722 722 722 722 667 667 611 556 556 556 556 556 556 889 556 556 556 ' +
    '556 556 278 278 278 278 611 611 611 611 611 611 611 584 611 611 611 611 611 556 611 556',
  'Times-Roman':
    '250 333 408 500 500 833 778 180 333 333 500 564 250 333 250 278 500 500 500 500 500 500 500 500 500 500 278 278 564 ' +
    '564 564 444 921 722 667 667 722 611 556 722 722 333 389 722 611 889 722 722 556 722 667 556 611 722 722 944 722 722 ' +
    '611 333 278 333 469 500 333 444 500 444 500 444 333 500 500 278 278 500 278 778 500 500 500 500 333 389 278 500 500 ' +
    '722 500 500 444 480 200 480 541 350 500 350 333 500 444 1000 500 500 333 1000 556 333 889 350 611 350 350 333 333 444 ' +
    '444 350 500 1000 333 980 389 333 722 350 444 722 250 333 500 500 500 500 200 500 333 760 276 500 564 333 760 333 400 ' +
    '564 300 300 333 500 453 250 333 300 310 500 750 750 750 444 722 722 722 722 722 722 889 667 611 611 611 611 333 333 ' +
    '333 333 722 722 722 722 722 722 722 564 722 722 722 722 722 722 556 500 444 444 444 444 444 444 667 444 444 444 444 ' +
    '444 278 278 278 278 500 500 500 500 500 500 500 564 500 500 500 500 500 500 500 500',
  'Times-Bold':
    '250 333 555 500 500 1000 833 278 333 333 500 570 250 333 250 278 500 500 500 500 500 500 500 500 500 500 333 333 570 ' +
    '570 570 500 930 722 667 722 722 667 611 778 778 389 500 778 667 944 722 778 611 778 722 556 667 722 722 1000 722 722 ' +
    '667 333 278 333 581 500 333 500 556 444 556 444 333 500 556 278 333 556 278 833 556 500 556 556 444 389 333 556 500 ' +
    '722 500 500 444 394 220 394 520 350 500 350 333 500 500 1000 500 500 333 1000 556 333 1000 350 667 350 350 333 333 ' +
    '500 500 350 500 1000 333 1000 389 333 722 350 444 722 250 333 500 500 500 500 220 500 333 747 300 500 570 333 747 333 ' +
    '400 570 300 300 333 556 540 250 333 300 330 500 750 750 750 500 722 722 722 722 722 722 1000 722 667 667 667 667 389 ' +
    '389 389 389 722 722 778 778 778 778 778 570 778 722 722 722 722 722 611 556 500 500 500 500 500 500 722 444 444 444 ' +
    '444 444 278 278 278 278 500 556 500 500 500 500 500 570 500 556 556 556 556 500 556 500',
  'Times-Italic':
    '250 333 420 500 500 833 778 214 333 333 500 675 250 333 250 278 500 500 500 500 500 500 500 500 500 500 333 333 675 ' +
    '675 675 500 920 611 611 667 722 611 611 722 722 333 444 667 556 833 667 722 611 722 611 500 556 722 611 833 611 556 ' +
    '556 389 278 389 422 500 333 500 500 444 500 444 278 500 500 278 278 444 278 722 500 500 500 500 389 389 278 500 444 ' +
    '667 444 444 389 400 275 400 541 350 500 350 333 500 556 889 500 500 333 1000 500 333 944 350 556 350 350 333 333 556 ' +
    '556 350 500 889 333 980 389 333 667 350 389 556 250 389 500 500 500 500 275 500 333 760 276 500 675 333 760 333 400 ' +
    '675 300 300 333 500 523 250 333 300 310 500 750 750 750 500 611 611 611 611 611 611 889 667 611 611 611 611 333 333 ' +
    '333 333 722 667 722 722 722 722 722 675 722 722 722 722 722 556 611 500 500 500 500 500 500 500 667 444 444 444 444 ' +
    '444 278 278 278 278 500 500 500 500 500 500 500 675 500 500 500 500 500 444 500 444',
  'Times-BoldItalic':
    '250 389 555 500 500 833 778 278 333 333 500 570 250 333 250 278 500 500 500 500 500 500 500 500 500 500 333 333 570 ' +
    '570 570 500 832 667 667 667 722 667 667 722 778 389 500 667 611 889 722 722 611 722 667 556 611 722 667 889 667 611 ' +
    '611 333 278 333 570 500 333 500 500 444 500 444 333 500 556 278 278 500 278 778 556 500 500 500 389 389 278 556 444 ' +
    '667 500 444 389 348 220 348 570 350 500 350 333 500 500 1000 500 500 333 1000 556 333 944 350 611 350 350 333 333 500 ' +
    '500 350 500 1000 333 1000 389 333 722 350 389 611 250 389 500 500 500 500 220 500 333 747 266 500 606 333 747 333 400 ' +
    '570 300 300 333 576 500 250 333 300 300 500 750 750 750 500 667 667 667 667 667 667 944 667 667 667 667 667 389 389 ' +
    '389 389 722 722 722 722 722 722 722 570 722 722 722 722 722 611 611 500 500 500 500 500 500 500 722 444 444 444 444 ' +
    '444 278 278 278 278 500 556 500 500 500 500 500 570 500 556 556 556 556 444 500 444',
};

const once = <T>(make: () => T): (() => T) => {
  let value: T | undefined;
  return () => (value ??= make());
};
const glyphNames = once(() => GLYPH_NAMES.split(' '));
const winAnsiChar = (code: number): string => (code >= 128 && code < 160 ? CP1252[code - 128] : String.fromCharCode(code));
const glyphChar = (glyph: string): string | undefined => {
  if (glyph === 'bullet') return '\u2022'; // (WinAnsi shows it for unused codes too)
  const at = glyphNames().indexOf(glyph);
  return at < 0 ? undefined : winAnsiChar(at + 32);
};
/** Where StandardEncoding has the letters of Windows-1252 that are not plain ASCII: the base of a standard font that names no other. */
const STANDARD_CODES: Record<number, string> = {
  39: 'quoteright', 96: 'quoteleft', 161: 'exclamdown', 162: 'cent', 163: 'sterling', 165: 'yen', 166: 'florin', 167: 'section', 168: 'currency', 169: 'quotesingle',
  170: 'quotedblleft', 171: 'guillemotleft', 172: 'guilsinglleft', 173: 'guilsinglright', 177: 'endash', 178: 'dagger', 179: 'daggerdbl', 180: 'periodcentered', 182: 'paragraph',
  183: 'bullet', 184: 'quotesinglbase', 185: 'quotedblbase', 186: 'quotedblright', 187: 'guillemotright', 188: 'ellipsis', 189: 'perthousand', 191: 'questiondown',
};
const winAnsiCodes = once(() => {
  const codes = new Map<string, number>();
  for (let code = 255; code >= 32; code--) if (code !== 127 && winAnsiChar(code) !== '\0') codes.set(winAnsiChar(code), code);
  return codes;
});

/** What is needed to write text with a font: the byte of a character and its width. */
interface FontUse {
  /** The font for the resources of the appearance. */
  font: Obj;
  codes: Map<string, number>;
  width(code: number): number;
}

/** The names Acrobat uses for the standard fonts in /DA; the family and style of a text box are read back from them. */
const FONT_KEYS: Record<string, [family: PdfFont, bold: boolean, italic: boolean, base: string, widths: string]> = {
  Helv: ['sans', false, false, 'Helvetica', 'Helvetica'],
  HeBo: ['sans', true, false, 'Helvetica-Bold', 'Helvetica-Bold'],
  HeOb: ['sans', false, true, 'Helvetica-Oblique', 'Helvetica'],
  HeBO: ['sans', true, true, 'Helvetica-BoldOblique', 'Helvetica-Bold'],
  TiRo: ['serif', false, false, 'Times-Roman', 'Times-Roman'],
  TiBo: ['serif', true, false, 'Times-Bold', 'Times-Bold'],
  TiIt: ['serif', false, true, 'Times-Italic', 'Times-Italic'],
  TiBI: ['serif', true, true, 'Times-BoldItalic', 'Times-BoldItalic'],
  Cour: ['mono', false, false, 'Courier', ''],
  CoBo: ['mono', true, false, 'Courier-Bold', ''],
  CoOb: ['mono', false, true, 'Courier-Oblique', ''],
  CoBO: ['mono', true, true, 'Courier-BoldOblique', ''],
};
const fontKey = (family: PdfFont, bold: boolean, italic: boolean): string =>
  Object.keys(FONT_KEYS).find((key) => FONT_KEYS[key][0] === family && FONT_KEYS[key][1] === bold && FONT_KEYS[key][2] === italic)!;

const widthTables = new Map<string, number[]>();
function standardFont(key: string): FontUse {
  const [, , , base, widths] = FONT_KEYS[key];
  if (widths && !widthTables.has(widths)) widthTables.set(widths, STANDARD_WIDTHS[widths].split(' ').map(Number));
  const table = widthTables.get(widths);
  return {
    font: dict({ Type: name('Font'), Subtype: name('Type1'), BaseFont: name(base), Encoding: name('WinAnsiEncoding') }),
    codes: winAnsiCodes(),
    width: (code) => (table ? table[code - 32] : 600),
  };
}

/** The bytes of a text in a font, or null when the font has no byte for one of its characters. */
function encodeWith(font: FontUse, text: string): string | null {
  let out = '';
  for (const char of text) {
    // (a font often has no code of its own for the no-break space and the soft hyphen)
    const code = font.codes.get(char === '\t' ? ' ' : char) ?? (char === '\xa0' ? font.codes.get(' ') : char === '\xad' ? font.codes.get('-') : undefined);
    if (code === undefined) return null;
    out += String.fromCharCode(code);
  }
  return out;
}

const textWidth = (font: FontUse, bytes: string, size: number): number => {
  let sum = 0;
  for (let i = 0; i < bytes.length; i++) sum += font.width(bytes.charCodeAt(i));
  return (sum * size) / 1000;
};

/** Lines of a text, broken at spaces (a word that is too long: anywhere). Works on the encoded bytes. */
function wrapLines(font: FontUse, bytes: string, size: number, width: number): string[] {
  const out: string[] = [];
  for (const line of bytes.split('\n')) {
    let from = 0;
    let used = 0;
    let space = -1;
    for (let i = 0; i < line.length; i++) {
      const code = line.charCodeAt(i);
      const w = (font.width(code) * size) / 1000;
      if (code !== 32 && used + w > width + 0.01 && i > from) {
        const to = space > from ? space : i;
        out.push(line.slice(from, to));
        from = space > from ? space + 1 : i;
        space = -1;
        used = textWidth(font, line.slice(from, i), size);
      }
      if (code === 32) space = i;
      used += w;
    }
    out.push(line.slice(from));
  }
  return out;
}

const splitText = (text: string): string => text.replace(/\r\n?/g, '\n');
/** encodeWith for text of several lines. */
function encodeLines(font: FontUse, text: string): string | null {
  const lines = splitText(text).split('\n').map((line) => encodeWith(font, line));
  return lines.includes(null) ? null : lines.join('\n');
}

// ===== TYPES OF THE MODEL AND THE OPS =====

export type PdfFont = 'sans' | 'serif' | 'mono';
/** [left, bottom, right, top] in points of the page, as in the PDF (y goes up, not turned with the page). */
export type PdfRect = [number, number, number, number];
export type PdfColor = [red: number, green: number, blue: number];

export interface PdfPageInfo {
  /** Stays the same during the session, also when the page moves. Ids are those of pdf.js ('12R'), so its elements can be found. */
  id: string;
  /** The visible part of the page (crop box). */
  box: PdfRect;
  /** 0, 90, 180 or 270 (clockwise). */
  rotate: number;
  /** The page's own name ('iv', 'A-3') when the file has page labels. */
  label?: string;
  /** The page number and the watermark FileStudio put on the page. */
  numbers?: string;
  watermark?: string;
  /** Header and footer of FileStudio as they were typed: left, middle and right with a tab between them. */
  header?: string;
  footer?: string;
  /** The crop box hides a part of the page. */
  cropped?: true;
  /** /UserUnit: the points of one unit of the boxes, when it is not 1. */
  unit?: number;
}

export type PdfShape = 'rect' | 'ellipse' | 'line' | 'arrow';
export type PdfAnnotType = 'highlight' | 'underline' | 'strikeout' | 'squiggly' | 'text' | 'ink' | 'image' | 'note' | PdfShape | 'stamp' | 'link' | 'field' | 'other'; // ('field': only in the page, a form field while the form is made)
export type PdfAnnotAction = 'move' | 'resize' | 'style' | 'text' | 'link' | 'delete';

export interface PdfAnnotInfo {
  id: string;
  type: PdfAnnotType;
  /** The PDF name of a kind that is only shown ('Line', 'FileAttachment', ...). */
  subtype?: string;
  rect: PdfRect;
  /** Highlight, underline, ...: 8 numbers per piece of text (x, y of top left, top right, bottom left, bottom right). */
  quads?: number[];
  /** Ink: x, y, x, y, ... of every line. */
  paths?: number[][];
  color?: PdfColor;
  opacity?: number;
  /** Ink, shapes: line width. */
  width?: number;
  /** Rectangle, ellipse: the colour inside. */
  fill?: PdfColor;
  /** Line, arrow: x, y of the start and of the end. */
  points?: number[];
  /** Link: the address, or the id of the page it goes to. */
  href?: string;
  to?: string;
  /** Text box: its text. Others: the comment. */
  text: string;
  author?: string;
  /** PDF date ('D:20260101120000Z'). */
  modified?: string;
  /** Text box. */
  size?: number;
  font?: PdfFont;
  bold?: boolean;
  italic?: boolean;
  align?: 'left' | 'center' | 'right';
  /** Text box, picture: turned (counter-clockwise) so that it stands upright on a page with this rotation. */
  rotate?: number;
  /** The id of the comment this one answers. */
  replyTo?: string;
  /** It is a part of the comment `replyTo` (/RT /Group), not an answer to it. */
  grouped?: true;
  /** The mark another program put on a comment ('Accepted', 'Completed'): such an answer has no text of its own. */
  state?: string;
  /** A kind that cannot have answers. */
  noReply?: true;
  /** The file hides it from the reader. */
  hidden?: boolean;
  /** Made by FileStudio (also in an earlier session): everything can be changed. */
  own: boolean;
  can: PdfAnnotAction[];
}

export type PdfFieldType = 'text' | 'check' | 'radio' | 'combo' | 'list' | 'button' | 'signature' | 'unknown';
export interface PdfFieldInfo {
  id: string;
  type: PdfFieldType;
  /** Full name ('person.address.city'). */
  name: string;
  /** Text for the user (/TU). */
  label?: string;
  /** text, combo: the text or export value. radio: the state name of the chosen button ('' = none). check: '' or the state name. */
  value: string;
  /** list: the chosen export values. */
  values?: string[];
  options?: { value: string; label: string }[];
  /** Why the field cannot be filled in. */
  locked?: string;
  multiline?: boolean;
  /** Text size in points (0 = the text fills the box), where the text stands, and one cell per letter: for the input on the page. */
  size?: number;
  align?: 'left' | 'center' | 'right';
  comb?: boolean;
  /** radio: one button always stays chosen. */
  keepOne?: true;
  /** list: more than one option; combo: own text is allowed. */
  multiple?: boolean;
  custom?: boolean;
  maxLength?: number;
  required?: boolean;
  /** The form has a script for this field (check, format, calculate). FileStudio does not run it. */
  script?: boolean;
  /** Made by FileStudio: it can be moved, changed and deleted. */
  own?: true;
  /** The boxes of the field on the page it is listed for. `state`: the value a check box or radio button stands for; `blank`: a dropdown whose value the file has no picture of (pdf.js leaves it empty). */
  boxes: { id: string; page: string; rect: PdfRect; state?: string; blank?: true }[];
}

export interface PdfPageContent {
  id: string;
  annots: PdfAnnotInfo[];
  /** Fields with a box on this page. */
  fields: PdfFieldInfo[];
}

/** One bookmark; the list has them in their order, `level` 0 = the top. */
export interface PdfBookmark {
  id: string;
  title: string;
  level: number;
  /** The page it goes to and the place there as pdf.js takes it ('XYZ', x, y, zoom); or an address. None: its page is gone, or it does something else. */
  to?: string;
  view?: (string | number | null)[];
  href?: string;
  /** The file shows it with its sub-bookmarks folded. */
  closed?: true;
  bold?: true;
  italic?: true;
}

/** What the file says about itself; '' = nothing. */
export interface PdfProperties {
  title: string;
  author: string;
  subject: string;
  keywords: string;
}

export interface PdfEditModel {
  /** The bytes the changes stand on (`id` = SHA-256): a page that has other bytes asks for them (read 'base'). */
  file: { size: number; id: string };
  pages: PdfPageInfo[];
  /** Pages with something to edit; a page that is not listed has none. */
  contents: PdfPageContent[];
  bookmarks: PdfBookmark[];
  /** Why the bookmarks cannot be changed. */
  bookmarksLocked?: string;
  properties: PdfProperties;
  /** Why the properties cannot be changed. */
  propertiesLocked?: string;
  /** The user's name on this computer, for notes and answers. */
  author: string;
  /** Names of the form fields a script of the form calculates. FileStudio does not run scripts: they keep their old value. */
  calculated?: string[];
  /** Why the form / the pages cannot be changed. */
  formLocked?: string;
  pagesLocked?: string;
}

export interface PdfChange {
  /** The new list, when pages were added, removed, moved or turned. */
  pages?: PdfPageInfo[];
  /** The new list, when bookmarks or pages changed. */
  bookmarks?: PdfBookmark[];
  properties?: PdfProperties;
  /** The full new content of every page the action touched. */
  contents: PdfPageContent[];
}

/** A drawn text for letters the standard PDF fonts do not have: a PNG with its size in points. */
export interface PdfTextPicture {
  data: Uint8Array;
  width: number;
  height: number;
}
/** `date`: milliseconds since 1970, set by the page (the engine has no clock: same edits = same bytes). */
interface PdfStamp {
  author?: string;
  date?: number;
}
export interface PdfTextStyle {
  size?: number;
  font?: PdfFont;
  bold?: boolean;
  italic?: boolean;
  align?: 'left' | 'center' | 'right';
}

/** A field FileStudio can make. A signature field is only a place for a signature of another program. */
export type PdfNewField = 'text' | 'check' | 'combo' | 'signature';
interface PdfFieldLook {
  label?: string;
  required?: boolean;
  /** text */
  multiline?: boolean;
  /** text, combo: size of the letters, 0 = as large as fits. */
  size?: number;
  /** combo */
  options?: string[];
}

export type PdfOp =
  | { kind: 'setField'; id: string; value: string | boolean | string[]; picture?: PdfTextPicture }
  /** `more`: the parts of the text on other pages (one selection = one step). */
  | ({ kind: 'addMarkup'; page: string; style: 'highlight' | 'underline' | 'strikeout'; quads: number[]; more?: { page: string; quads: number[] }[]; color: PdfColor; opacity?: number; text?: string } & PdfStamp)
  /** The box grows downwards with its text; `rotate` = the rotation of the page. */
  | ({ kind: 'addText'; page: string; rect: PdfRect; text: string; color: PdfColor; rotate?: number; picture?: PdfTextPicture } & PdfTextStyle & PdfStamp)
  | ({ kind: 'addInk'; page: string; paths: number[][]; color: PdfColor; width: number; opacity?: number; text?: string } & PdfStamp)
  /** PNG or JPEG. `text`: what the picture shows (alternative text). */
  | ({ kind: 'addImage'; page: string; rect: PdfRect; data: Uint8Array; rotate?: number; text?: string } & PdfStamp)
  /** `at`: the top left corner of the icon. */
  | ({ kind: 'addNote'; page: string; at: [number, number]; text: string; color?: PdfColor } & PdfStamp)
  /** `points`: two corners of the box, or the start and the end of the line. */
  | ({ kind: 'addShape'; page: string; shape: PdfShape; points: number[]; color: PdfColor; width: number; opacity?: number; fill?: PdfColor | null; text?: string } & PdfStamp)
  /** The first line of the text is large; `at`: the middle of the stamp. */
  | ({ kind: 'addStamp'; page: string; at: [number, number]; text: string; color: PdfColor; rotate?: number; picture?: PdfTextPicture } & PdfStamp)
  /** To an address (`href`) or to a page (`to`). */
  | ({ kind: 'addLink'; page: string; rect: PdfRect; quads?: number[]; href?: string; to?: string } & PdfStamp)
  | ({ kind: 'changeAnnot'; id: string; text?: string; color?: PdfColor; opacity?: number; width?: number; rect?: PdfRect; points?: number[]; fill?: PdfColor | null; href?: string; to?: string; picture?: PdfTextPicture } & PdfTextStyle & PdfStamp)
  | { kind: 'moveAnnots'; ids: string[]; dx: number; dy: number }
  | { kind: 'deleteAnnots'; ids: string[] }
  | { kind: 'rotatePages'; pages: string[]; by: 90 | 180 | 270 }
  | { kind: 'deletePages'; pages: string[] }
  /** `before`: the page they go in front of; null = the end. */
  | { kind: 'movePages'; pages: string[]; before: string | null }
  /** Pages of another PDF; `take`: their numbers from 0 (default: all). */
  | { kind: 'insertPages'; data: Uint8Array; take?: number[]; before: string | null }
  /** An empty page as large as the page `like`. */
  | { kind: 'addPage'; like: string; before: string | null }
  /** The copies stand after the last of the pages. */
  | { kind: 'duplicatePages'; pages: string[] }
  /** These replace what FileStudio put there before, on every page. */
  | { kind: 'addNumbers'; pages: string[]; format: PdfNumberFormat; start: number; place: PdfNumberPlace; size: number; color: PdfColor }
  | { kind: 'addWatermark'; pages: string[]; text: string; color: PdfColor; opacity: number; diagonal: boolean; scale: number; picture?: PdfTextPicture }
  /** `texts`: left, middle, right; {page} and {pages} stand for the number of the page and of all pages. `pictures`: for texts the fonts cannot write. */
  | { kind: 'addHeader'; pages: string[]; where: 'header' | 'footer'; texts: string[]; size: number; color: PdfColor; pictures?: (PdfTextPicture | null)[] }
  | { kind: 'removeMarks'; what: PdfPageMark }
  /** `at`: the top left corner of the view, in points of the PDF. `parent` null = the top level; `before` null = the end. */
  | { kind: 'addBookmark'; title: string; page: string; at: [number, number]; parent: string | null; before: string | null }
  | { kind: 'changeBookmark'; id: string; title?: string; page?: string; at?: [number, number] }
  | { kind: 'moveBookmark'; id: string; parent: string | null; before: string | null }
  /** With the bookmarks below it. */
  | { kind: 'deleteBookmark'; id: string }
  | ({ kind: 'addReply'; id: string; text: string } & PdfStamp)
  /** All pages of PDFs, and pictures as pages. `size`: the page for a picture in points, null = as large as the picture. `bookmarks`: one for each file, with the bookmarks it has below. */
  | { kind: 'insertFiles'; files: PdfNewFile[]; before: string | null; size: [number, number] | null; margin: number; bookmarks: boolean }
  /** `margins`: what goes away at the left, top, right and bottom, as the reader sees the page, in points of the paper (1/72 inch). */
  | { kind: 'cropPages'; pages: string[]; margins: [number, number, number, number] }
  | { kind: 'uncropPages'; pages: string[] }
  | ({ kind: 'addField'; page: string; type: PdfNewField; rect: PdfRect; name: string; rotate?: number } & PdfFieldLook)
  | ({ kind: 'changeField'; id: string; name?: string; rect?: PdfRect; picture?: PdfTextPicture } & PdfFieldLook)
  | { kind: 'moveFields'; ids: string[]; dx: number; dy: number }
  | { kind: 'deleteFields'; ids: string[] }
  /** Only what changes; '' takes it out of the file. */
  | ({ kind: 'setProperties' } & Partial<PdfProperties>)
  /** Comments made here (not notes and links) and / or the form become a part of the content of their pages. */
  | { kind: 'flatten'; comments: boolean; fields: boolean };

export interface PdfNewFile {
  type: 'pdf' | 'picture';
  name: string;
  data: Uint8Array;
}

/** In the order they are drawn. */
const PAGE_MARKS = ['watermark', 'header', 'footer', 'numbers'] as const;
export type PdfPageMark = (typeof PAGE_MARKS)[number];
const NUMBER_FORMATS = ['1', '1 / 9', 'Page 1', 'Page 1 of 9'] as const;
export type PdfNumberFormat = (typeof NUMBER_FORMATS)[number];
const NUMBER_PLACES = ['top-left', 'top-center', 'top-right', 'bottom-left', 'bottom-center', 'bottom-right'] as const;
export type PdfNumberPlace = (typeof NUMBER_PLACES)[number];

export const PDF_OPS = [
  'setField', 'addMarkup', 'addText', 'addInk', 'addImage', 'addNote', 'changeAnnot', 'moveAnnots', 'deleteAnnots', 'rotatePages', 'deletePages', 'movePages', 'insertPages',
  'addShape', 'addStamp', 'addLink', 'addPage', 'duplicatePages', 'addNumbers', 'addWatermark', 'addHeader', 'removeMarks',
  'addBookmark', 'changeBookmark', 'moveBookmark', 'deleteBookmark', 'addReply', 'insertFiles', 'cropPages', 'uncropPages', 'addField', 'changeField', 'moveFields', 'deleteFields', 'setProperties', 'flatten',
] as const;

const LABELS: Record<PdfOp['kind'], string> = {
  setField: 'Fill In Form', addMarkup: 'Mark Text', addText: 'Add Text', addInk: 'Draw', addImage: 'Add Picture', addNote: 'Add Note', changeAnnot: 'Change Comment',
  moveAnnots: 'Move', deleteAnnots: 'Delete Comment', rotatePages: 'Turn Pages', deletePages: 'Delete Pages', movePages: 'Move Pages', insertPages: 'Insert Pages',
  addShape: 'Add Shape', addStamp: 'Add Stamp', addLink: 'Add Link', addPage: 'Add Blank Page', duplicatePages: 'Duplicate Pages', addNumbers: 'Add Page Numbers', addWatermark: 'Add Watermark',
  addHeader: 'Add Header or Footer', removeMarks: 'Remove Text from Pages', addBookmark: 'Add Bookmark', changeBookmark: 'Change Bookmark', moveBookmark: 'Move Bookmark', deleteBookmark: 'Delete Bookmark',
  addReply: 'Answer Comment', insertFiles: 'Insert Files', cropPages: 'Crop Pages', uncropPages: 'Show Whole Pages', addField: 'Add Form Field', changeField: 'Change Form Field',
  moveFields: 'Move Form Field', deleteFields: 'Delete Form Field', setProperties: 'Change Document Properties', flatten: 'Flatten',
};

// ===== THE DOCUMENT: FILE + NEW OBJECTS =====

const blocked = (text: string): never => {
  throw new EngineRefusal('blocked', text);
};
const invalid = (text = 'FileStudio could not read this change. Nothing was changed.'): never => {
  throw new EngineRefusal('invalid', text);
};

/** Values a page takes from the page tree above it when it has none of its own. */
const INHERITED = ['Resources', 'MediaBox', 'CropBox', 'Rotate'] as const;

interface PageNode {
  num: number;
  parent: number;
  inherited: Partial<Record<(typeof INHERITED)[number], Obj>>;
}

/** The key of the changes of the trailer in the map of changed objects: it is a dictionary without a number. */
const TRAILER = -1;

/** Reads the document at one state. `changed` holds the objects that are not (or not like this) in the file. */
class View {
  constructor(
    readonly file: PdfFile,
    readonly changed: ReadonlyMap<number, Obj>,
  ) {}

  object(num: number): Obj {
    const value = this.changed.get(num);
    return value !== undefined ? value : this.file.get(num);
  }
  /** Follows references. */
  value(value: Obj | undefined): Obj {
    for (let i = 0; value instanceof Ref; i++) {
      if (i > 20) throw new Damaged('references in a circle');
      value = this.object(value.num);
    }
    return value ?? null;
  }
  dict(value: Obj | undefined): Dict | null {
    const found = this.value(value);
    return found instanceof Dict ? found : found instanceof Stream ? found.dict : null;
  }
  at(from: Dict | null, key: string): Obj {
    return this.value(from?.raw(key));
  }
  list(value: Obj | undefined): Obj[] {
    const found = this.value(value);
    return Array.isArray(found) ? found : [];
  }
  number(value: Obj | undefined, or: number): number {
    const found = this.value(value);
    return typeof found === 'number' ? found : or;
  }
  numbers(value: Obj | undefined): number[] | null {
    const items = this.list(value).map((item) => this.value(item));
    return items.length && items.every((item) => typeof item === 'number') ? (items as number[]) : null;
  }
  rect(value: Obj | undefined): PdfRect | null {
    const n = this.numbers(value);
    return n && n.length === 4 ? [Math.min(n[0], n[2]), Math.min(n[1], n[3]), Math.max(n[0], n[2]), Math.max(n[1], n[3])] : null;
  }
  ref(num: number): Ref {
    return new Ref(num, this.file.gen(num));
  }
  /** The id pdf.js gives this object. */
  id(num: number): string {
    const gen = this.file.gen(num);
    return gen ? `${num}R${gen}` : `${num}R`;
  }
  root(): { num: number; dict: Dict } {
    const ref = this.file.trailer.raw('Root');
    const found = this.dict(ref);
    if (!(ref instanceof Ref) || !found) throw new Damaged('no catalog');
    return { num: ref.num, dict: found };
  }

  /** Title, author, ... of the document. */
  info(): Obj {
    return this.dict(this.changed.get(TRAILER) ?? null)?.raw('Info') ?? this.file.trailer.raw('Info') ?? null;
  }

  /** The boxes of a form field by its number (fieldOf). */
  readonly fieldBoxes = new Map<number, number[]>();
  /** Read once: Split copies out of the same view for every new file. */
  places: ((value: Obj) => Obj[] | null) | undefined;
  markSources: MarkSource[] | undefined;
  private pageList: PageNode[] | undefined;
  /** The pages in their order. */
  pages(): PageNode[] {
    if (this.pageList) return this.pageList;
    const out: PageNode[] = [];
    const seen = new Set<number>();
    const walk = (ref: Obj | undefined, parent: number, inherited: PageNode['inherited'], depth: number): void => {
      if (!(ref instanceof Ref) || seen.has(ref.num) || depth > MAX_DEPTH) throw new Damaged('the list of pages is not a tree');
      seen.add(ref.num);
      const node = this.dict(ref);
      if (!node) throw new Damaged(`page ${out.length + 1} is missing`);
      if (!node.has('Kids')) {
        out.push({ num: ref.num, parent, inherited });
        return;
      }
      const below = { ...inherited };
      for (const key of INHERITED) if (node.has(key)) below[key] = node.raw(key);
      for (const kid of this.list(node.raw('Kids'))) walk(kid, ref.num, below, depth + 1);
    };
    walk(this.root().dict.raw('Pages'), 0, {}, 0);
    return (this.pageList = out);
  }

  /** A value of a page, its own or inherited. */
  pageValue(page: PageNode, key: (typeof INHERITED)[number]): Obj {
    return this.value(this.dict(this.object(page.num))?.raw(key) ?? page.inherited[key]);
  }
  pageRotate(page: PageNode): number {
    const angle = this.pageValue(page, 'Rotate');
    return typeof angle === 'number' && angle % 90 === 0 ? ((angle % 360) + 360) % 360 : 0;
  }
  pageBox(page: PageNode): PdfRect {
    // As pdf.js: the crop box inside the media box, US Letter when there is none.
    const size = (box: PdfRect | null): PdfRect | null => (box && box[2] > box[0] && box[3] > box[1] ? box : null);
    const media = size(this.rect(this.pageValue(page, 'MediaBox'))) ?? [0, 0, 612, 792];
    const crop = size(this.rect(this.pageValue(page, 'CropBox'))) ?? media;
    const both: PdfRect = [Math.max(media[0], crop[0]), Math.max(media[1], crop[1]), Math.min(media[2], crop[2]), Math.min(media[3], crop[3])];
    return size(both) ?? media;
  }
  /** Object numbers of the annotations of a page; one that stands directly in the list has no number (null). */
  annots(page: number): (number | null)[] {
    return this.list(this.dict(this.object(page))?.raw('Annots')).map((item) => (item instanceof Ref ? item.num : null));
  }
}

const isCropped = (view: View, page: PageNode): boolean => {
  const [box, media] = [view.pageBox(page), view.rect(view.pageValue(page, 'MediaBox'))];
  return !!media && box.some((v, i) => Math.abs(v - media[i]) > 0.01);
};

type Labels = Map<number, { style?: string; prefix: string; value: number }>;

/** The page labels by page (object number), or null when the file has none. */
function readLabels(view: View): Labels | null {
  const tree = view.dict(view.root().dict.raw('PageLabels'));
  if (!tree) return null;
  const ranges: { from: number; style?: string; prefix: string; first: number }[] = [];
  const seen = new Set<Dict>();
  const walk = (node: Dict | null, depth: number): void => {
    if (!node || depth > MAX_DEPTH || seen.has(node)) throw new Damaged('wrong page labels');
    seen.add(node);
    const nums = view.list(node.raw('Nums'));
    for (let i = 0; i + 1 < nums.length; i += 2) {
      const from = view.value(nums[i]);
      const label = view.dict(nums[i + 1]);
      if (typeof from !== 'number' || !label) throw new Damaged('wrong page labels');
      const style = view.at(label, 'S');
      ranges.push({ from, style: style instanceof Name ? style.name : undefined, prefix: decodeText(view.at(label, 'P')), first: view.number(label.raw('St'), 1) });
    }
    for (const kid of view.list(node.raw('Kids'))) walk(view.dict(kid), depth + 1);
  };
  walk(tree, 0);
  ranges.sort((a, b) => a.from - b.from);
  const out: Labels = new Map();
  let at = -1;
  view.pages().forEach((page, i) => {
    while (at + 1 < ranges.length && ranges[at + 1].from <= i) at++;
    const range = ranges[at];
    out.set(page.num, range ? { style: range.style, prefix: range.prefix, value: range.first + i - range.from } : { style: 'D', prefix: '', value: i + 1 });
  });
  return out;
}

function labelText({ style, prefix, value }: { style?: string; prefix: string; value: number }): string {
  if (style === 'D') return prefix + value;
  if (style === 'R' || style === 'r') {
    let text = '';
    let left = value;
    for (const [sign, size] of [['M', 1000], ['CM', 900], ['D', 500], ['CD', 400], ['C', 100], ['XC', 90], ['L', 50], ['XL', 40], ['X', 10], ['IX', 9], ['V', 5], ['IV', 4], ['I', 1]] as const) {
      while (left >= size && text.length < 100) {
        text += sign;
        left -= size;
      }
    }
    return prefix + (style === 'r' ? text.toLowerCase() : text);
  }
  if (style === 'A' || style === 'a') {
    const letter = String.fromCharCode((style === 'A' ? 65 : 97) + ((value - 1) % 26));
    return prefix + letter.repeat(Math.min(100, Math.floor((value - 1) / 26) + 1));
  }
  return prefix;
}

function pageInfos(view: View): PdfPageInfo[] {
  const labels = readLabels(view);
  return view.pages().map((page) => {
    const label = labels?.get(page.num);
    const marks = PAGE_MARKS.map((mark) => [mark, markText(view, page, mark)]).filter(([, text]) => text !== undefined);
    return {
      id: view.id(page.num), box: view.pageBox(page), rotate: view.pageRotate(page), ...(label ? { label: labelText(label) } : {}),
      ...Object.fromEntries(marks), ...(isCropped(view, page) ? { cropped: true as const } : {}), ...(userUnit(view, page) === 1 ? {} : { unit: userUnit(view, page) }),
    };
  });
}

// ===== READING ANNOTATIONS =====

/** Comments made by FileStudio have a name (/NM) that starts with this. */
const OWN = 'filestudio-';
const TYPES: Record<string, PdfAnnotType> = { Highlight: 'highlight', Underline: 'underline', StrikeOut: 'strikeout', Squiggly: 'squiggly', FreeText: 'text', Ink: 'ink', Stamp: 'image', Text: 'note' };
/** Kinds of other programs that can be moved (all their points are known) and deleted. */
const SHAPES = ['Line', 'Square', 'Circle', 'Polygon', 'PolyLine', 'Caret'];
/** The shapes FileStudio draws, and their PDF names. The same kinds of other programs stay 'other': they can have looks FileStudio does not draw. */
const SHAPE_NAMES: Record<PdfShape, string> = { rect: 'Square', ellipse: 'Circle', line: 'Line', arrow: 'Line' };
const isShape = (type: PdfAnnotType): type is PdfShape => Object.hasOwn(SHAPE_NAMES, type);
const MARKUP: PdfAnnotType[] = ['highlight', 'underline', 'strikeout', 'squiggly'];

const ALIGN = ['left', 'center', 'right'] as const;
const round = (value: number): number => Math.round(value * 1e5) / 1e5;
const roundAll = (values: number[]): number[] => values.map(round);

/** Font name, size and colour of a default appearance text ("/Helv 12 Tf 0 0 1 rg"); `rest` = all but the font. */
function parseDA(text: string): { font: string; size: number; color: PdfColor; rest: string } {
  const tf = /\/([^\s/[\]()<>]+)\s+(-?[\d.]+)\s+Tf/.exec(text);
  const rest = (tf ? text.replace(tf[0], ' ') : text).trim();
  const n = String.raw`(-?[\d.]+)\s+`;
  const rgb = new RegExp(`${n}${n}${n}rg`).exec(rest);
  const cmyk = new RegExp(`${n}${n}${n}${n}k(?![a-zA-Z])`).exec(rest);
  const gray = new RegExp(`${n}g(?![a-zA-Z])`).exec(rest);
  const at = (m: RegExpExecArray, i: number): number => Math.min(1, Math.max(0, Number(m[i]) || 0));
  const color: PdfColor = rgb
    ? [at(rgb, 1), at(rgb, 2), at(rgb, 3)]
    : cmyk
      ? ([1, 2, 3].map((i) => (1 - at(cmyk, i)) * (1 - at(cmyk, 4))) as PdfColor)
      : gray
        ? [at(gray, 1), at(gray, 1), at(gray, 1)]
        : [0, 0, 0];
  return { font: tf?.[1] ?? '', size: Math.abs(Number(tf?.[2] ?? 0)) || 0, color, rest };
}

function readColor(view: View, value: Obj | undefined): PdfColor | undefined {
  const c = view.numbers(value);
  if (!c) return undefined;
  if (c.length === 1) return [c[0], c[0], c[0]];
  if (c.length === 3) return [c[0], c[1], c[2]];
  if (c.length === 4) return [0, 1, 2].map((i) => round((1 - c[i]) * (1 - c[3]))) as PdfColor;
  return undefined;
}

/** The kind of an annotation FileStudio made that looks like another one by its PDF name. */
function ownType(view: View, a: Dict, subtype: string): PdfAnnotType | undefined {
  if (subtype === 'Square') return 'rect';
  if (subtype === 'Circle') return 'ellipse';
  if (subtype === 'Line') return isName(view.value(view.list(a.raw('LE'))[1]), 'ClosedArrow') ? 'arrow' : 'line';
  if (subtype === 'Stamp' && a.has('Name')) return 'stamp'; // (a picture has no name)
  return subtype === 'Link' ? 'link' : undefined;
}

/** Kinds that are not "markup": only these cannot have answers. */
const NO_REPLY = ['Link', 'Movie', 'Screen', 'RichMedia', '3D'];

/** One annotation for the page, or null for a kind that is not a comment (links of others, form fields, the window of a comment). */
function readAnnot(view: View, id: number): PdfAnnotInfo | null {
  const a = view.dict(view.object(id));
  const subtype = view.at(a, 'Subtype');
  if (!a || !(subtype instanceof Name) || ['Widget', 'Popup', 'PrinterMark', 'TrapNet', 'Watermark'].includes(subtype.name)) return null;
  const own = decodeText(view.at(a, 'NM')).startsWith(OWN);
  if (subtype.name === 'Link' && !own) return null;
  const type = (own ? ownType(view, a, subtype.name) : undefined) ?? (Object.hasOwn(TYPES, subtype.name) ? TYPES[subtype.name] : 'other');
  const rect = view.rect(a.raw('Rect'));
  if (!rect) return null;
  const flags = view.number(a.raw('F'), 0);
  const can: PdfAnnotAction[] = [];
  const fixed = (flags & (64 | 128)) !== 0; // read-only, locked
  const lockedText = (flags & (64 | 512)) !== 0;
  const known = type !== 'other' || SHAPES.includes(subtype.name);
  if (!fixed && known) {
    if (!MARKUP.includes(type)) can.push('move');
    if (own && !MARKUP.includes(type) && type !== 'note') can.push('resize');
    if (own || type === 'highlight' || type === 'underline' || type === 'strikeout') if (type !== 'image' && type !== 'link') can.push('style');
    if (type === 'link') can.push('link');
  }
  // The text of a box of another program can have formats of its own (/RC): only its own program can change it without a loss.
  if (!lockedText && (own || type !== 'text') && type !== 'link') can.push('text');
  if (!fixed && (known || subtype.name === 'FileAttachment')) can.push('delete');
  const info: PdfAnnotInfo = { id: view.id(id), type, rect: roundAll(rect) as PdfRect, text: splitText(decodeText(view.at(a, 'Contents'))), own, can };
  if (type === 'other') info.subtype = subtype.name;
  if (flags & (2 | 32)) info.hidden = true;
  const color = readColor(view, a.raw('C'));
  if (color) info.color = color;
  const opacity = view.number(a.raw('CA'), 1);
  if (opacity !== 1) info.opacity = opacity;
  if (a.has('T')) info.author = decodeText(view.at(a, 'T'));
  if (a.has('M')) info.modified = decodeText(view.at(a, 'M'));
  const reply = a.raw('IRT');
  if (reply instanceof Ref) {
    info.replyTo = view.id(reply.num);
    if (isName(view.at(a, 'RT'), 'Group')) info.grouped = true;
    if (a.has('StateModel')) info.state = decodeText(view.at(a, 'State'));
  }
  if (NO_REPLY.includes(subtype.name)) info.noReply = true;
  if (MARKUP.includes(type)) {
    const quads = view.numbers(a.raw('QuadPoints'));
    if (quads && quads.length % 8 === 0) info.quads = quads;
  } else if (type === 'ink') {
    info.paths = view.list(a.raw('InkList')).flatMap((path) => view.numbers(path) ?? []).length ? view.list(a.raw('InkList')).map((path) => view.numbers(path) ?? []) : [];
    info.width = view.number(view.dict(a.raw('BS'))?.raw('W'), view.numbers(a.raw('Border'))?.[2] ?? 1);
  } else if (type === 'text') {
    const da = parseDA(decodeText(view.at(a, 'DA')));
    const font = Object.hasOwn(FONT_KEYS, da.font) ? FONT_KEYS[da.font] : FONT_KEYS.Helv;
    Object.assign(info, { size: da.size || 12, font: font[0], bold: font[1], italic: font[2], color: da.color, align: ALIGN[view.number(a.raw('Q'), 0)] ?? 'left' });
  }
  if (isShape(type)) {
    info.width = view.number(view.dict(a.raw('BS'))?.raw('W'), 1);
    const line = view.numbers(a.raw('L'));
    const fill = type === 'rect' || type === 'ellipse' ? readColor(view, a.raw('IC')) : undefined;
    if (line?.length === 4 && SHAPE_NAMES[type] === 'Line') info.points = line;
    if (fill) info.fill = fill;
  } else if (type === 'link') {
    const uri = view.at(view.dict(a.raw('A')), 'URI');
    const page = view.list(a.raw('Dest'))[0];
    if (uri instanceof Str) info.href = uri.bytes;
    else if (page instanceof Ref) info.to = view.id(page.num);
  }
  if (type === 'text' || type === 'image' || type === 'stamp') {
    const rotate = view.number(a.raw('Rotate'), 0);
    if (rotate) info.rotate = ((rotate % 360) + 360) % 360;
  }
  return info;
}

// ===== READING FORM FIELDS =====

const FIELD_READ_ONLY = 1;
const FIELD_REQUIRED = 2;
const TEXT_MULTILINE = 1 << 12;
const TEXT_PASSWORD = 1 << 13;
const TEXT_FILE = 1 << 20;
const TEXT_COMB = 1 << 24;
const TEXT_RICH = 1 << 25;
const BUTTON_KEEP_ONE = 1 << 14;
const BUTTON_RADIO = 1 << 15;
const BUTTON_PUSH = 1 << 16;
const BUTTON_UNISON = 1 << 25;
const CHOICE_COMBO = 1 << 17;
const CHOICE_EDIT = 1 << 18;
const CHOICE_MULTI = 1 << 21;

/** A form field: the dictionary with its value. Its boxes are its /Kids without a name of their own, or itself. */
interface Field {
  num: number;
  widgets: number[];
}

/** The field a box on a page belongs to. */
function fieldOf(view: View, widget: number): Field | null {
  let num_ = widget;
  for (let i = 0; i < MAX_DEPTH; i++) {
    const node = view.dict(view.object(num_));
    if (!node) return null;
    if (node.has('T') || !(node.raw('Parent') instanceof Ref)) {
      let widgets = view.fieldBoxes.get(num_);
      if (!widgets) {
        const kids = view.list(node.raw('Kids')).flatMap((kid) => (kid instanceof Ref && !view.dict(kid)?.has('T') ? [kid.num] : []));
        view.fieldBoxes.set(num_, (widgets = kids.length ? kids : [num_]));
      }
      return { num: num_, widgets };
    }
    num_ = (node.raw('Parent') as Ref).num;
  }
  return null;
}

/** A value of a field, its own or of the fields above it, or of the form. */
function fieldValue(view: View, num_: number, key: string, fromForm = false): Obj {
  let node = view.dict(view.object(num_));
  for (let i = 0; node && i < MAX_DEPTH; i++) {
    if (node.has(key)) return view.at(node, key);
    node = view.dict(node.raw('Parent'));
  }
  return fromForm ? view.at(view.dict(view.root().dict.raw('AcroForm')), key) : null;
}

function fieldName(view: View, num_: number): string {
  const parts: string[] = [];
  let node = view.dict(view.object(num_));
  for (let i = 0; node && i < MAX_DEPTH; i++) {
    if (node.has('T')) parts.unshift(decodeText(view.at(node, 'T')));
    node = view.dict(node.raw('Parent'));
  }
  return parts.join('.');
}

function fieldType(view: View, num_: number): { type: PdfFieldType; flags: number } {
  const kind = fieldValue(view, num_, 'FT');
  const flags = Number(fieldValue(view, num_, 'Ff') ?? 0) || 0;
  const text = kind instanceof Name ? kind.name : '';
  const type: PdfFieldType =
    text === 'Tx' ? 'text'
    : text === 'Sig' ? 'signature'
    : text === 'Ch' ? (flags & CHOICE_COMBO ? 'combo' : 'list')
    : text !== 'Btn' ? 'unknown'
    : flags & BUTTON_PUSH ? 'button'
    : flags & BUTTON_RADIO ? 'radio' : 'check';
  return { type, flags };
}

/** The name of the "on" look of a check box or radio button; null when it has none. */
function onState(view: View, widget: number): string | null {
  const normal = view.at(view.dict(view.dict(view.object(widget))?.raw('AP')), 'N');
  if (!(normal instanceof Dict)) return null;
  return [...normal.map.keys()].find((key) => key !== 'Off') ?? null;
}

function fieldOptions(view: View, num_: number): { value: string; label: string }[] {
  const options = fieldValue(view, num_, 'Opt');
  return view.list(options).map((item) => {
    const pair = view.value(item);
    if (Array.isArray(pair)) return { value: decodeText(view.value(pair[0])), label: decodeText(view.value(pair[1] ?? pair[0])) };
    return { value: decodeText(pair), label: decodeText(pair) };
  });
}

/** Hidden or NoView: no program shows this box, so its value is not for the user. */
const isHidden = (view: View, widget: number): boolean => (view.number(view.dict(view.object(widget))?.raw('F'), 0) & 34) !== 0;

function readField(view: View, { num: num_, widgets }: Field, pageOf: Map<number, number>): PdfFieldInfo {
  const { type, flags } = fieldType(view, num_);
  const value = fieldValue(view, num_, 'V');
  const label = decodeText(view.at(view.dict(view.object(num_)), 'TU'));
  const button = type === 'check' || type === 'radio';
  const info: PdfFieldInfo = {
    id: view.id(num_),
    type,
    name: fieldName(view, num_),
    ...(label ? { label } : {}),
    value: button ? (value instanceof Name && value.name !== 'Off' ? value.name : '') : value instanceof Str ? splitText(decodeText(value)) : '',
    boxes: widgets.flatMap((w) => {
      if (isHidden(view, w)) return [];
      const page = pageOf.get(w);
      const rect = view.rect(view.dict(view.object(w))?.raw('Rect'));
      const state = button ? onState(view, w) : null;
      const blank = type === 'combo' && value instanceof Str && view.at(view.dict(view.dict(view.object(w))?.raw('AP')), 'N') === null;
      return page !== undefined && rect ? [{ id: view.id(w), page: view.id(page), rect, ...(state !== null ? { state } : {}), ...(blank ? { blank } : {}) }] : [];
    }),
  };
  if (type === 'combo' || type === 'list') info.options = fieldOptions(view, num_);
  if (type === 'list') info.values = value instanceof Str ? [decodeText(value)] : view.list(value).map((item) => decodeText(view.value(item)));
  if (type === 'text') {
    if (flags & TEXT_MULTILINE) info.multiline = true;
    const max = fieldValue(view, num_, 'MaxLen');
    if (typeof max === 'number' && max > 0) info.maxLength = max;
  }
  if (type === 'text' || type === 'combo' || type === 'list') {
    const box = widgets.map((w) => view.dict(view.object(w))).find((w) => w?.has('DA'));
    info.size = parseDA(decodeText(view.at(box ?? null, 'DA')) || decodeText(fieldValue(view, num_, 'DA', true))).size;
    info.align = ALIGN[Number(fieldValue(view, num_, 'Q', true) ?? 0)] ?? 'left';
    if (flags & TEXT_COMB && type === 'text' && info.maxLength) info.comb = true;
  }
  if (type === 'radio' && flags & BUTTON_KEEP_ONE) info.keepOne = true;
  if (type === 'list' && flags & CHOICE_MULTI) info.multiple = true;
  if (type === 'combo' && flags & CHOICE_EDIT) info.custom = true;
  if (flags & FIELD_REQUIRED) info.required = true;
  if (fieldValue(view, num_, 'AA') instanceof Dict) info.script = true;
  if (isOwnField(view, { num: num_, widgets })) info.own = true;
  const locked = whyLocked(view, num_, type, flags, value, widgets);
  if (locked) info.locked = locked;
  return info;
}

/** FileStudio makes fields of one box, and gives the box a name like its comments. */
const isOwnField = (view: View, { num: num_, widgets }: Field): boolean =>
  widgets.length === 1 && widgets[0] === num_ && decodeText(view.at(view.dict(view.object(num_)), 'NM')).startsWith(OWN);

/** The fields that take their value from a script: the form's list of them (/CO), and those with a "calculate" action. */
function calculated(view: View): string[] {
  const found = new Set<string>();
  const add = (num_: number): void => void found.add(fieldName(view, num_));
  const seen = new Set<number>();
  for (const page of view.pages()) {
    for (const id of view.annots(page.num)) {
      const field = id !== null && isName(view.at(view.dict(view.object(id)), 'Subtype'), 'Widget') ? fieldOf(view, id) : null;
      if (!field || seen.has(field.num)) continue;
      seen.add(field.num);
      const actions = fieldValue(view, field.num, 'AA');
      if (actions instanceof Dict && actions.has('C')) add(field.num);
    }
  }
  for (const ref of view.list(view.dict(view.root().dict.raw('AcroForm'))?.raw('CO')).slice(0, 10_000)) if (ref instanceof Ref && view.dict(ref)) add(ref.num);
  found.delete('');
  return [...found].slice(0, 100);
}

function whyLocked(view: View, num_: number, type: PdfFieldType, flags: number, value: Obj, widgets: number[]): string | undefined {
  if (flags & FIELD_READ_ONLY) return 'This field is read-only.';
  if (type === 'button') return 'This is a button with an action. FileStudio does not run actions.';
  if (type === 'signature') return 'This field is for a digital signature. FileStudio cannot sign.';
  if (type === 'unknown') return 'FileStudio does not know this kind of field.';
  if (type === 'text' && flags & TEXT_PASSWORD) return 'This is a password field. FileStudio does not save passwords in a file.';
  if (type === 'text' && flags & TEXT_FILE) return 'This field takes a file. FileStudio cannot fill it in.';
  if (type === 'text' && (flags & TEXT_RICH || fieldValue(view, num_, 'RV') !== null)) return 'This field has formatted text that would be lost.';
  if (value instanceof Stream || widgets.some((w) => view.dict(view.object(w))?.has('PMD'))) return 'FileStudio cannot fill in this kind of field.';
  if ((type === 'check' || type === 'radio') && widgets.every((w) => onState(view, w) === null)) return 'This box has no picture for "checked" in the file.';
  return undefined;
}

/** Comments and fields of the given pages (all when not given). */
function readContents(view: View, only?: ReadonlySet<number>): PdfPageContent[] {
  const pageOf = new Map<number, number>();
  for (const page of view.pages()) for (const id of view.annots(page.num)) if (id !== null) pageOf.set(id, page.num);
  const fields = new Map<number, { info: PdfFieldInfo; boxes: Map<string, PdfFieldInfo['boxes']> }>();
  const out: PdfPageContent[] = [];
  for (const page of view.pages()) {
    if (only && !only.has(page.num)) continue;
    const content: PdfPageContent = { id: view.id(page.num), annots: [], fields: [] };
    const seen = new Set<number>();
    for (const id of view.annots(page.num)) {
      if (id === null) continue;
      const annot = readAnnot(view, id);
      if (annot) content.annots.push(annot);
      if (!isName(view.at(view.dict(view.object(id)), 'Subtype'), 'Widget') || isHidden(view, id)) continue;
      const field = fieldOf(view, id);
      if (!field || seen.has(field.num)) continue;
      seen.add(field.num);
      let known = fields.get(field.num);
      if (!known) {
        const info = readField(view, field, pageOf);
        const boxes = new Map<string, PdfFieldInfo['boxes']>();
        for (const box of info.boxes) {
          const list = boxes.get(box.page);
          if (list) list.push(box);
          else boxes.set(box.page, [box]);
        }
        fields.set(field.num, (known = { info, boxes }));
      }
      content.fields.push({ ...known.info, boxes: known.boxes.get(content.id) ?? [] });
    }
    if (only || content.annots.length || content.fields.length) out.push(content);
  }
  return out;
}

// ===== CHANGES =====

/** Changes the state during one op; `before` brings the old state back (undo, or a throw in the middle). */
class Change {
  readonly before = new Map<number, Obj | undefined>();
  /** Pages (object numbers) whose content the page has to draw again. */
  readonly touched = new Set<number>();
  pagesChanged = false;
  bookmarksChanged = false;
  propertiesChanged = false;
  private current: View | undefined;

  constructor(
    readonly file: PdfFile,
    private readonly objects: Map<number, Obj>,
    public next: number,
  ) {}

  get view(): View {
    return (this.current ??= new View(this.file, this.objects));
  }
  set(num_: number, value: Obj): void {
    if (!this.before.has(num_)) this.before.set(num_, this.objects.get(num_));
    this.objects.set(num_, value);
    this.current = undefined; // the list of pages can be another one now
  }
  /** Changes keys of a dictionary (or of the dictionary of a stream). */
  edit(num_: number, changes: Record<string, Obj | undefined>): void {
    const old = this.view.object(num_);
    if (old instanceof Dict) this.set(num_, old.with(changes));
    else if (old instanceof Stream) this.set(num_, new Stream(old.dict.with(changes), old.data));
    else throw new Error(`object ${num_} is not a dictionary`);
  }
  add(value: Obj): Ref {
    const num_ = Math.max(this.next, this.file.highest + 1);
    this.next = num_ + 1;
    if (num_ > MAX_OBJECTS) blocked('This PDF is too large to be changed.');
    this.set(num_, value);
    return refOf(num_);
  }
}

// ----- drawing -----

const rotation = (angle: number): number[] => (angle === 90 ? [0, 1, -1, 0, 0, 0] : angle === 180 ? [-1, 0, 0, -1, 0, 0] : angle === 270 ? [0, -1, 1, 0, 0, 0] : [1, 0, 0, 1, 0, 0]);
/** Size of a box as the reader sees it. */
const upright = (rect: PdfRect, angle: number): [width: number, height: number] =>
  angle % 180 ? [rect[3] - rect[1], rect[2] - rect[0]] : [rect[2] - rect[0], rect[3] - rect[1]];
/** The box with a new size: its top left corner (as the reader sees it) stays. */
function resized(rect: PdfRect, angle: number, width: number, height: number): PdfRect {
  const [x1, y1, x2, y2] = rect;
  if (angle === 90) return [x1, y1, x1 + height, y1 + width];
  if (angle === 180) return [x2 - width, y1, x2, y1 + height];
  if (angle === 270) return [x2 - height, y2 - width, x2, y2];
  return [x1, y2 - height, x1 + width, y2];
}

const rgb = (color: PdfColor, op: 'rg' | 'RG'): string => `${color.map(num).join(' ')} ${op}`;

/** An appearance: a drawing in the box [0 0 width height], or in page coordinates when `box` is given. */
function drawing(content: string, box: number[], resources: Record<string, Obj | undefined>, matrix?: number[]): Stream {
  return makeStream({ Type: name('XObject'), Subtype: name('Form'), BBox: roundAll(box), ...(matrix && matrix.some((v, i) => v !== [1, 0, 0, 1, 0, 0][i]) ? { Matrix: matrix } : {}), Resources: dict(resources) }, content);
}

const graphicsState = (opacity: number, multiply: boolean): Dict =>
  dict({ GS0: dict({ Type: name('ExtGState'), ca: opacity, CA: opacity, AIS: false, ...(multiply ? { BM: name('Multiply') } : {}) }) });

function markupLook(style: PdfAnnotType, quads: number[], color: PdfColor, opacity: number): { look: Stream; rect: PdfRect } {
  const parts = ['/GS0 gs'];
  const xs: number[] = [];
  const ys: number[] = [];
  let pad = 0;
  for (let i = 0; i < quads.length; i += 8) {
    const q = quads.slice(i, i + 8);
    xs.push(q[0], q[2], q[4], q[6]);
    ys.push(q[1], q[3], q[5], q[7]);
    if (style === 'highlight') {
      parts.push(`${rgb(color, 'rg')} ${num(q[0])} ${num(q[1])} m ${num(q[2])} ${num(q[3])} l ${num(q[6])} ${num(q[7])} l ${num(q[4])} ${num(q[5])} l h f`);
      continue;
    }
    // A line along the text, a part of the letter height above its bottom edge.
    const height = Math.hypot(q[0] - q[4], q[1] - q[5]);
    const up = style === 'strikeout' ? 0.42 : 0.08;
    const line = Math.min(3, Math.max(0.5, height / 16));
    pad = Math.max(pad, line);
    const point = (bottom: number, top: number): string => `${num(q[bottom] + (q[top] - q[bottom]) * up)} ${num(q[bottom + 1] + (q[top + 1] - q[bottom + 1]) * up)}`;
    parts.push(`${rgb(color, 'RG')} ${num(line)} w ${point(4, 0)} m ${point(6, 2)} l S`);
  }
  const rect: PdfRect = [Math.min(...xs) - pad, Math.min(...ys) - pad, Math.max(...xs) + pad, Math.max(...ys) + pad];
  return { look: drawing(parts.join('\n'), rect, { ExtGState: graphicsState(opacity, style === 'highlight') }), rect: roundAll(rect) as PdfRect };
}

/** Bezier curves through the middle of the points: a drawing by hand looks smooth, a line of two points stays straight. */
function inkLook(paths: number[][], color: PdfColor, width: number, opacity: number): { look: Stream; rect: PdfRect } {
  const parts = [`/GS0 gs ${rgb(color, 'RG')} ${num(width)} w 1 J 1 j`];
  let [x1, y1, x2, y2] = [Infinity, Infinity, -Infinity, -Infinity];
  for (const p of paths) {
    for (let i = 0; i < p.length; i += 2) {
      x1 = Math.min(x1, p[i]);
      x2 = Math.max(x2, p[i]);
      y1 = Math.min(y1, p[i + 1]);
      y2 = Math.max(y2, p[i + 1]);
    }
    let line = `${num(p[0])} ${num(p[1])} m`;
    let [x, y] = p;
    for (let i = 2; i < p.length - 2; i += 2) {
      const [cx, cy] = [p[i], p[i + 1]];
      const [ex, ey] = [(cx + p[i + 2]) / 2, (cy + p[i + 3]) / 2];
      line += ` ${num(x + ((cx - x) * 2) / 3)} ${num(y + ((cy - y) * 2) / 3)} ${num(ex + ((cx - ex) * 2) / 3)} ${num(ey + ((cy - ey) * 2) / 3)} ${num(ex)} ${num(ey)} c`;
      [x, y] = [ex, ey];
    }
    // A single point is a dot: a line of no length with round ends.
    parts.push(`${line} ${num(p[p.length - 2])} ${num(p[p.length - 1])} l S`);
  }
  const pad = width / 2 + 0.5;
  const rect: PdfRect = [x1 - pad, y1 - pad, x2 + pad, y2 + pad];
  return { look: drawing(parts.join('\n'), rect, { ExtGState: graphicsState(opacity, false) }), rect: roundAll(rect) as PdfRect };
}

/** A box with round corners; with half of its size as the radius it is an ellipse. */
function roundBox(x: number, y: number, width: number, height: number, rx: number, ry: number): string {
  const [x2, y2, kx, ky] = [x + width, y + height, rx * 0.44772, ry * 0.44772];
  const p = (...v: number[]): string => v.map(num).join(' ');
  return `${p(x + rx, y)} m ${p(x2 - rx, y)} l ${p(x2 - kx, y, x2, y + ky, x2, y + ry)} c ${p(x2, y2 - ry)} l ${p(x2, y2 - ky, x2 - kx, y2, x2 - rx, y2)} c ${p(x + rx, y2)} l ${p(x + kx, y2, x, y2 - ky, x, y2 - ry)} c ${p(x, y + ry)} l ${p(x, y + ky, x + kx, y, x + rx, y)} c h`;
}

/** The look of a shape and the values it is drawn from. */
function shapeParts(type: PdfShape, points: number[], color: PdfColor, width: number, opacity: number, fill: PdfColor | null): { entries: Record<string, Obj | undefined>; look: Stream; rect: PdfRect } {
  const [x1, y1, x2, y2] = points;
  const parts = [`/GS0 gs ${rgb(color, 'RG')} ${num(width)} w`];
  const arrow = type === 'arrow';
  let rect: PdfRect;
  if (arrow || type === 'line') {
    // One filled outline, so that a see-through arrow is not darker where its head begins.
    const length = Math.hypot(x2 - x1, y2 - y1);
    if (length < 1) return invalid('This line is too short.');
    const [dx, dy] = [(x2 - x1) / length, (y2 - y1) / length];
    const head = arrow ? Math.min(length, width * 3 + 6) : 0;
    const [half, wide] = [width / 2, Math.max(width / 2, head * 0.4)];
    const sides: [number, number][] = arrow ? [[0, half], [length - head, half], [length - head, wide], [length, 0], [length - head, -wide], [length - head, -half], [0, -half]] : [[0, half], [length, half], [length, -half], [0, -half]];
    const outline = sides.map(([along, side]) => [x1 + dx * along - dy * side, y1 + dy * along + dx * side]);
    parts.push(`${rgb(color, 'rg')} ${outline.map(([x, y], i) => `${num(x)} ${num(y)} ${i ? 'l' : 'm'}`).join(' ')} h f`);
    const [xs, ys] = [outline.map((p) => p[0]), outline.map((p) => p[1])];
    rect = [Math.min(...xs) - 1, Math.min(...ys) - 1, Math.max(...xs) + 1, Math.max(...ys) + 1];
  } else {
    rect = [Math.min(x1, x2), Math.min(y1, y2), Math.max(x1, x2), Math.max(y1, y2)];
    const [w, h] = [rect[2] - rect[0], rect[3] - rect[1]];
    if (w < 1 || h < 1) return invalid('This shape is too small.');
    const line = Math.min(width, w / 2, h / 2);
    const path = (inset: number): string => {
      const box = [rect[0] + inset, rect[1] + inset, w - inset * 2, h - inset * 2] as const;
      return type === 'rect' ? `${box.map(num).join(' ')} re` : roundBox(...box, box[2] / 2, box[3] / 2);
    };
    // (see-through: the inside ends where the line begins, or both would show there)
    if (fill) parts.push(`${rgb(fill, 'rg')} ${path(opacity < 1 ? line : line / 2)} f`);
    parts.push(`${num(line)} w ${path(line / 2)} S`);
  }
  rect = roundAll(rect) as PdfRect;
  const straight = SHAPE_NAMES[type] === 'Line';
  return {
    rect,
    look: drawing(parts.join('\n'), rect, { ExtGState: graphicsState(opacity, false) }),
    entries: {
      Rect: rect, L: straight ? roundAll(points) : undefined, LE: arrow ? [name('None'), name('ClosedArrow')] : undefined,
      C: color, IC: arrow ? color : (!straight && fill) || undefined, CA: opacity === 1 ? undefined : opacity, BS: dict({ W: width, S: name('S') }),
    },
  };
}

/** A frame with the text in it: the first line large and bold, the others small. */
function stampLook(change: Change, text: string, color: PdfColor, angle: number, picture?: PdfTextPicture): { look: Stream; width: number; height: number } {
  const pad = 9;
  const parts: string[] = [];
  const resources: Record<string, Obj | undefined> = {};
  let [width, height] = [picture?.width ?? 0, picture?.height ?? 0];
  if (picture) {
    resources.XObject = dict({ Im0: addPicture(change, picture.data).ref });
    parts.push(`q ${num(width)} 0 0 ${num(height)} ${pad} ${pad} cm /Im0 Do Q`);
  } else {
    const rows = text.split('\n').map((line, i) => {
      const [key, size] = i ? (['Helv', 10] as const) : (['HeBo', 24] as const);
      const bytes = encodeWith(standardFont(key), line) ?? invalid(NEEDS_PICTURE);
      return { key, size, bytes, width: textWidth(standardFont(key), bytes, size) };
    });
    resources.Font = dict({ HeBo: standardFont('HeBo').font, Helv: standardFont('Helv').font });
    width = Math.max(...rows.map((row) => row.width));
    height = rows.reduce((sum, row) => sum + row.size * PDF_TEXT_LINE, 0);
    let y = height + pad;
    for (const row of rows) {
      parts.push(`BT ${rgb(color, 'rg')} /${row.key} ${row.size} Tf ${num(pad + (width - row.width) / 2)} ${num(y - row.size * TEXT_BASELINE)} Td ${stringSource(row.bytes)} Tj ET`);
      y -= row.size * PDF_TEXT_LINE;
    }
  }
  [width, height] = [width + pad * 2, height + pad * 2];
  parts.push(`${rgb(color, 'RG')} 2.5 w ${roundBox(1.25, 1.25, width - 2.5, height - 2.5, 6, 6)} S`);
  return { look: drawing(parts.join('\n'), [0, 0, width, height], resources, rotation(angle)), width, height };
}

/** The place of a stamp: around a point, but whole on the page. */
function stampRect(view: View, page: PageNode, [x, y]: number[], width: number, height: number, angle: number): PdfRect {
  const box = view.pageBox(page);
  const [w, h] = angle % 180 ? [height, width] : [width, height];
  const k = Math.min(1, ((box[2] - box[0]) * 0.95) / w, ((box[3] - box[1]) * 0.95) / h);
  const left = Math.min(Math.max(x - (w * k) / 2, box[0]), box[2] - w * k);
  const bottom = Math.min(Math.max(y - (h * k) / 2, box[1]), box[3] - h * k);
  return roundAll([left, bottom, left + w * k, bottom + h * k]) as PdfRect;
}

/** First baseline of a text box as a part of the font size: where a browser puts it for PDF_TEXT_LINE. */
const TEXT_BASELINE = 0.9465;
const NEEDS_PICTURE = 'This text has letters that the standard PDF fonts do not have, and the page did not send a picture of them.';

interface TextLook {
  text: string;
  size: number;
  color: PdfColor;
  key: string;
  align: 'left' | 'center' | 'right';
}

/** The look of a text box and its box, which gets the height its lines need. */
function textLook(change: Change, style: TextLook, rect: PdfRect, angle: number, picture?: PdfTextPicture): { look: Stream; rect: PdfRect } {
  const matrix = rotation(angle);
  if (picture) {
    const box = resized(rect, angle, picture.width, picture.height);
    const image = addPicture(change, picture.data);
    return { look: drawing(`q ${num(picture.width)} 0 0 ${num(picture.height)} 0 0 cm /Im0 Do Q`, [0, 0, picture.width, picture.height], { XObject: dict({ Im0: image.ref }) }, matrix), rect: roundAll(box) as PdfRect };
  }
  const font = standardFont(style.key);
  const bytes = encodeLines(font, style.text) ?? invalid(NEEDS_PICTURE);
  const width = upright(rect, angle)[0];
  const lines = wrapLines(font, bytes, style.size, width);
  if (lines.length > 5000) invalid('This text is too long for one text box.');
  const height = lines.length * style.size * PDF_TEXT_LINE;
  const parts = [`BT ${rgb(style.color, 'rg')} /${style.key} ${num(style.size)} Tf`];
  lines.forEach((line, i) => {
    const free = width - textWidth(font, line, style.size);
    const x = style.align === 'center' ? free / 2 : style.align === 'right' ? free : 0;
    parts.push(`1 0 0 1 ${num(x)} ${num(height - (i * PDF_TEXT_LINE + TEXT_BASELINE) * style.size)} Tm ${stringSource(line)} Tj`);
  });
  parts.push('ET');
  return { look: drawing(parts.join('\n'), [0, 0, width, height], { Font: dict({ [style.key]: font.font }) }, matrix), rect: roundAll(resized(rect, angle, width, height)) as PdfRect };
}

/** The small speech bubble of a note, 20 x 20 points. */
function noteLook(color: PdfColor): Stream {
  return drawing(
    `${rgb(color, 'rg')} 0.25 0.25 0.25 RG 1 w 1 j 1 5 m 1 19 l 19 19 l 19 5 l 9 5 l 5 1 l 5 5 l h B 4 15 m 16 15 l 4 12 m 16 12 l 4 9 m 12 9 l S`,
    [0, 0, 20, 20],
    {},
  );
}

// ----- pictures -----

const MAX_PIXELS = 50_000_000;
const BAD_PICTURE = 'FileStudio cannot read this picture. Use a PNG or JPEG file.';

interface Picture {
  ref: Ref;
  width: number;
  height: number;
  /** EXIF orientation of a photo (1-8): how it has to be turned. */
  turn: number;
}

function addPicture(change: Change, data: Uint8Array): Picture {
  const bytes = Buffer.from(data.buffer, data.byteOffset, data.byteLength);
  if (bytes.length > 8 && bytes.toString('latin1', 0, 8) === '\x89PNG\r\n\x1a\n') return addPng(change, bytes);
  if (bytes[0] === 0xff && bytes[1] === 0xd8) return addJpeg(change, bytes);
  return invalid(BAD_PICTURE);
}

const imageDict = (width: number, height: number, bits: number, space: Obj, more: Record<string, Obj | undefined>): Record<string, Obj | undefined> => ({
  Type: name('XObject'), Subtype: name('Image'), Width: width, Height: height, BitsPerComponent: bits, ColorSpace: space, ...more,
});

function addPng(change: Change, bytes: Buffer): Picture {
  const data: Buffer[] = [];
  let head: Buffer | undefined;
  let palette: Buffer | undefined;
  let clear: Buffer | undefined;
  for (let at = 8; at + 12 <= bytes.length; ) {
    const length = bytes.readUInt32BE(at);
    const type = bytes.toString('latin1', at + 4, at + 8);
    const body = bytes.subarray(at + 8, at + 8 + length);
    if (body.length !== length) invalid(BAD_PICTURE);
    if (type === 'IHDR') head = body;
    else if (type === 'PLTE') palette = body;
    else if (type === 'tRNS') clear = body;
    else if (type === 'IDAT') data.push(body);
    else if (type === 'IEND') break;
    at += length + 12;
  }
  if (!head || head.length < 13 || !data.length) return invalid(BAD_PICTURE);
  const [width, height, bits, kind] = [head.readUInt32BE(0), head.readUInt32BE(4), head[8], head[9]];
  const channels = ({ 0: 1, 2: 3, 3: 1, 4: 2, 6: 4 } as Record<number, number>)[kind];
  if (!channels || !width || !height || ![1, 2, 4, 8, 16].includes(bits) || width * height > MAX_PIXELS || (kind === 3 && !palette)) return invalid(BAD_PICTURE);
  if (head[12] !== 0 || ((kind > 3 || clear) && bits !== 8)) return invalid('FileStudio cannot use this kind of PNG (interlaced or 16 bit). Save it as a normal PNG first.');
  const packed = Buffer.concat(data);
  const row = Math.ceil((width * channels * bits) / 8);
  let raw: Buffer;
  try {
    raw = inflateSync(packed, { maxOutputLength: (row + 1) * height + 64 });
  } catch {
    return invalid(BAD_PICTURE);
  }
  if (raw.length < (row + 1) * height) return invalid(BAD_PICTURE);
  const space: Obj = kind === 3 ? [name('Indexed'), name('DeviceRGB'), Math.floor(palette!.length / 3) - 1, new Str(palette!.toString('latin1'))] : name(channels < 3 ? 'DeviceGray' : 'DeviceRGB');
  if (kind <= 3 && !clear) {
    // A PDF reads the lines of a PNG as they are.
    const parms = dict({ Predictor: 15, Colors: channels, BitsPerComponent: bits, Columns: width });
    return { ref: change.add(new Stream(dict(imageDict(width, height, bits, space, { Filter: name('FlateDecode'), DecodeParms: parms, Length: packed.length })), packed)), width, height, turn: 1 };
  }
  const pixels = unfilterPng(raw.subarray(0, (row + 1) * height), channels, row);
  const mask = Buffer.alloc(width * height, 255);
  const colors = kind === 6 ? 3 : 1;
  const plain = kind > 3 ? Buffer.alloc(width * height * colors) : pixels;
  for (let i = 0; i < width * height; i++) {
    if (kind > 3) {
      for (let c = 0; c < colors; c++) plain[i * colors + c] = pixels[i * channels + c];
      mask[i] = pixels[i * channels + colors];
    } else if (kind === 3) mask[i] = clear![pixels[i]] ?? 255;
    else if (kind === 0) mask[i] = clear!.readUInt16BE(0) === pixels[i] ? 0 : 255;
    else if ([0, 1, 2].every((c) => clear!.readUInt16BE(c * 2) === pixels[i * 3 + c])) mask[i] = 0;
  }
  const maskRef = change.add(makeStream(imageDict(width, height, 8, name('DeviceGray'), {}), mask));
  return { ref: change.add(makeStream(imageDict(width, height, 8, space, { SMask: maskRef }), plain)), width, height, turn: 1 };
}

function addJpeg(change: Change, bytes: Buffer): Picture {
  let turn = 1;
  let adobe = false;
  for (let at = 2; at + 9 < bytes.length; ) {
    if (bytes[at] !== 0xff) return invalid(BAD_PICTURE);
    const marker = bytes[at + 1];
    if (marker === 0xff) {
      at++;
      continue;
    }
    const length = bytes.readUInt16BE(at + 2);
    const body = bytes.subarray(at + 4, at + 2 + length);
    if (marker === 0xe1 && body.toString('latin1', 0, 6) === 'Exif\0\0') turn = exifTurn(body.subarray(6));
    if (marker === 0xee && body.toString('latin1', 0, 5) === 'Adobe') adobe = true;
    if (marker >= 0xc0 && marker <= 0xc2) {
      const [bits, height, width, parts] = [body[0], body.readUInt16BE(1), body.readUInt16BE(3), body[5]];
      if (bits !== 8 || !width || !height || width * height > MAX_PIXELS || ![1, 3, 4].includes(parts)) return invalid(BAD_PICTURE);
      const space = name(parts === 1 ? 'DeviceGray' : parts === 3 ? 'DeviceRGB' : 'DeviceCMYK');
      const more = { Filter: name('DCTDecode'), Length: bytes.length, ...(parts === 4 && adobe ? { Decode: [1, 0, 1, 0, 1, 0, 1, 0] } : {}) };
      return { ref: change.add(new Stream(dict(imageDict(width, height, 8, space, more)), new Uint8Array(bytes))), width, height, turn };
    }
    if (marker === 0xda || marker === 0xd9 || length < 2) break;
    at += 2 + length;
  }
  return invalid(BAD_PICTURE);
}

function exifTurn(tiff: Buffer): number {
  const little = tiff.toString('latin1', 0, 2) === 'II';
  const short = (at: number): number => (at + 2 <= tiff.length ? (little ? tiff.readUInt16LE(at) : tiff.readUInt16BE(at)) : 0);
  if (tiff.length < 8) return 1;
  const ifd = little ? tiff.readUInt32LE(4) : tiff.readUInt32BE(4);
  for (let i = 0; i < short(ifd); i++) {
    const at = ifd + 2 + i * 12;
    if (short(at) === 0x0112) return short(at + 8) >= 1 && short(at + 8) <= 8 ? short(at + 8) : 1;
  }
  return 1;
}

/** Maps the unit square of the picture to itself, turned as EXIF says. */
const EXIF_MATRIX: Record<number, string> = {
  1: '1 0 0 1 0 0', 2: '-1 0 0 1 1 0', 3: '-1 0 0 -1 1 1', 4: '1 0 0 -1 0 1', 5: '0 -1 -1 0 1 1', 6: '0 -1 1 0 0 1', 7: '0 1 1 0 0 0', 8: '0 1 -1 0 1 0',
};

// ===== FORM: THE LOOK OF A FIELD =====

/** The font of a field's /DA when this text can be written with it safely; else the standard font that is nearest to it. */
function fieldFont(view: View, key: string, looks: Dict | null, text: string): { font: FontUse; key: string } {
  const form = view.dict(view.root().dict.raw('AcroForm'));
  for (const resources of [view.dict(form?.raw('DR')), view.dict(looks?.raw('Resources'))]) {
    const raw = view.dict(resources?.raw('Font'))?.raw(key);
    const found = raw === undefined ? null : simpleFont(view, raw);
    if (found && encodeLines(found, text) !== null) return { font: found, key };
  }
  const lower = key.toLowerCase();
  const standard = Object.hasOwn(FONT_KEYS, key) ? key : /^(co|cour)/.test(lower) ? 'Cour' : /^(ti|times)/.test(lower) ? 'TiRo' : 'Helv';
  return { font: standardFont(standard), key: `Fs${standard}` };
}

function simpleFont(view: View, raw: Obj): FontUse | null {
  const font = view.dict(raw);
  const kind = view.at(font, 'Subtype');
  const base = view.at(font, 'BaseFont');
  if (!font || !(kind instanceof Name) || !(base instanceof Name) || !['Type1', 'TrueType'].includes(kind.name)) return null;
  // Only some letters of the font are in the file ("ABCDEF+Arial"): the new text could need others.
  if (/^[A-Z]{6}\+/.test(base.name) || /symbol|dingbat/i.test(base.name)) return null;
  const standard = Object.values(FONT_KEYS).find((entry) => entry[3] === base.name);
  const encoding = view.value(font.raw('Encoding'));
  const table = encoding instanceof Dict ? view.at(encoding, 'BaseEncoding') : encoding;
  if (!isName(table, 'WinAnsiEncoding') && !(standard && encoding !== null)) return null;
  // Without WinAnsi as the base only the ASCII letters are where Windows-1252 has them.
  const all = isName(table, 'WinAnsiEncoding');
  const codes = new Map([...winAnsiCodes()].filter(([, code]) => all || (code > 31 && code < 127 && code !== 39 && code !== 96)));
  if (!all && table === null) for (const [code, glyph] of Object.entries(STANDARD_CODES)) codes.set(glyphChar(glyph)!, Number(code));
  if (encoding instanceof Dict) {
    let code = 0;
    for (const item of view.list(encoding.raw('Differences'))) {
      if (typeof item === 'number') code = item;
      else if (item instanceof Name) {
        for (const [char, old] of codes) if (old === code) codes.delete(char);
        const char = glyphChar(item.name);
        if (char !== undefined) codes.set(char, code);
        code++;
      }
    }
  }
  const widths = view.numbers(font.raw('Widths'));
  const first = view.number(font.raw('FirstChar'), 0);
  if (!widths && !standard) return null;
  if (widths && !standard) for (const [char, code] of codes) if (!widths[code - first]) codes.delete(char);
  const own = standard && standardFont(Object.keys(FONT_KEYS).find((key) => FONT_KEYS[key] === standard)!);
  const chars = new Map([...codes].map(([char, code]) => [code, char]));
  const missing = view.number(view.dict(font.raw('FontDescriptor'))?.raw('MissingWidth'), 500);
  return { font: raw, codes, width: (code) => widths?.[code - first] ?? (own ? own.width(own.codes.get(chars.get(code)!)!) : missing) };
}

/** Background and border of a box from its /MK and /BS. */
function boxLook(view: View, widget: Dict, width: number, height: number): { content: string; border: number } {
  const mk = view.dict(widget.raw('MK'));
  const back = readColor(view, mk?.raw('BG'));
  const line = readColor(view, mk?.raw('BC'));
  const bs = view.dict(widget.raw('BS'));
  const border = line ? view.number(bs?.raw('W'), view.numbers(widget.raw('Border'))?.[2] ?? 1) : 0;
  const style = view.at(bs, 'S');
  let content = back ? `q ${rgb(back, 'rg')} 0 0 ${num(width)} ${num(height)} re f Q\n` : '';
  if (line && border > 0) {
    const dash = isName(style, 'D') ? `[${(view.numbers(bs?.raw('D')) ?? [3]).map(num).join(' ')}] 0 d ` : '';
    const shape = isName(style, 'U') ? `0 ${num(border / 2)} m ${num(width)} ${num(border / 2)} l` : `${num(border / 2)} ${num(border / 2)} ${num(width - border)} ${num(height - border)} re`;
    content += `q ${rgb(line, 'RG')} ${num(border)} w ${dash}${shape} S Q\n`;
  }
  // A raised or sunken border is drawn as a plain one, but the text stays inside of both of its lines.
  return { content, border: isName(style, 'B') || isName(style, 'I') ? border * 2 : border };
}

/** The new look of one box of a text, combo or list field. */
function fieldLook(change: Change, field: Field, widget: number, info: PdfFieldInfo, flags: number, picture: { ref: Ref; width: number; height: number } | null): void {
  const { view } = change;
  const box = view.dict(view.object(widget))!;
  const rect = view.rect(box.raw('Rect')) ?? invalid();
  const looks = view.dict(box.raw('AP'));
  const old = view.value(looks?.raw('N'));
  let [width, height] = [rect[2] - rect[0], rect[3] - rect[1]];
  if (width <= 0 || height <= 0) return; // a hidden field has no look
  const angle = ((view.number(view.dict(box.raw('MK'))?.raw('R'), 0) % 360) + 360) % 360;
  let matrix: number[] = angle === 90 ? [0, 1, -1, 0, width, 0] : angle === 180 ? [-1, 0, 0, -1, width, height] : angle === 270 ? [0, -1, 1, 0, 0, height] : [1, 0, 0, 1, 0, 0];
  if (angle % 180) [width, height] = [height, width];
  const frame = boxLook(view, box, width, height);
  let before = frame.content;
  let after = '';
  let resources = dict({});
  // Another program drew this box: only its text is replaced, between the marks that stand around it.
  const oldBox = old instanceof Stream ? view.rect(old.dict.raw('BBox')) : null;
  const text = old instanceof Stream && oldBox ? unpack(old, (v) => view.value(v))?.toString('latin1') : undefined;
  const marks = text === undefined ? null : /^([\s\S]*?\/Tx\s+BMC)[\s\S]*(\bEMC[\s\S]*)$/.exec(text);
  if (old instanceof Stream && oldBox && marks && oldBox[0] === 0 && oldBox[1] === 0 && !marks[2].slice(3).includes('BMC')) {
    before = marks[1].slice(0, marks[1].lastIndexOf('/Tx'));
    after = marks[2].slice(3);
    [width, height] = [oldBox[2], oldBox[3]];
    matrix = view.numbers(old.dict.raw('Matrix')) ?? [1, 0, 0, 1, 0, 0];
    resources = view.dict(old.dict.raw('Resources')) ?? resources;
  }
  const da = parseDA(decodeText(view.at(box, 'DA')) || decodeText(fieldValue(view, field.num, 'DA', true)));
  const shown = info.type === 'combo' ? (info.options?.find((o) => o.value === info.value)?.label ?? info.value) : info.value;
  const letters = picture ? '' : info.type === 'list' ? (info.options ?? []).map((o) => o.label).join('\n') : shown;
  const { font, key } = fieldFont(view, da.font, old instanceof Stream ? old.dict : null, letters);
  const align = Number(view.value(box.raw('Q')) ?? fieldValue(view, field.num, 'Q', true) ?? 0) || 0;
  const pad = Math.max(2, frame.border * 2);
  const inner = Math.max(1, width - pad * 2);
  const at = (used: number): number => (align === 1 ? (width - used) / 2 : align === 2 ? width - pad - used : pad);
  const multiline = !!info.multiline;
  const body: string[] = [];
  let ref: Ref | undefined;
  if (picture) {
    ref = picture.ref;
    const y = multiline || info.type === 'list' ? height - pad - picture.height : (height - picture.height) / 2;
    body.push(`${num(picture.width)} 0 0 ${num(picture.height)} ${num(info.type === 'list' ? pad : at(picture.width))} ${num(y)} cm /FsText Do`);
  } else if (info.type === 'list') {
    listLook(font, key, da, info, height, width, pad, body);
  } else {
    const bytes = encodeLines(font, shown) ?? invalid(NEEDS_PICTURE);
    const start = `BT ${da.rest || '0 g'} ${nameSource(key)}`;
    if (multiline) {
      let size = da.size || 12;
      let lines = wrapLines(font, bytes, size, inner);
      if (!da.size) while (size > 4 && lines.length * size * 1.15 > height - pad * 2) lines = wrapLines(font, bytes, --size, inner);
      body.push(`${start} ${num(size)} Tf`);
      lines.forEach((line, i) => body.push(`1 0 0 1 ${num(at(textWidth(font, line, size)))} ${num(height - pad - size * (0.93 + i * 1.15))} Tm ${stringSource(line)} Tj`));
    } else {
      const one = bytes.replaceAll('\n', ' ');
      const cells = flags & TEXT_COMB && info.maxLength ? width / info.maxLength : 0;
      const fit = Math.min(12 * 6, (height - frame.border * 2) / 1.35);
      const natural = textWidth(font, one, 1);
      const size = da.size || Math.max(4, cells || !natural ? fit : Math.min(fit, inner / natural));
      const y = (height - size * 0.718) / 2;
      body.push(`${start} ${num(size)} Tf`);
      if (cells) {
        const skip = align === 1 ? Math.floor((info.maxLength! - one.length) / 2) : align === 2 ? info.maxLength! - one.length : 0;
        [...one].forEach((char, i) => body.push(`1 0 0 1 ${num((i + skip + 0.5) * cells - textWidth(font, char, size) / 2)} ${num(y)} Tm ${stringSource(char)} Tj`));
      } else {
        body.push(`1 0 0 1 ${num(Math.max(align ? 0 : pad, at(textWidth(font, one, size))))} ${num(y)} Tm ${stringSource(one)} Tj`);
      }
    }
    body.push('ET');
  }
  const b = frame.border;
  const content = `${before}/Tx BMC\nq ${num(b)} ${num(b)} ${num(Math.max(0, width - b * 2))} ${num(Math.max(0, height - b * 2))} re W n\n${body.join('\n')}\nQ\nEMC${after}`;
  if (ref) resources = resources.with({ XObject: (view.dict(resources.raw('XObject')) ?? dict({})).with({ FsText: ref }) });
  else resources = resources.with({ Font: (view.dict(resources.raw('Font')) ?? dict({})).with({ [key]: font.font }) });
  const look = drawing(content, [0, 0, width, height], {}, matrix);
  const made = change.add(new Stream(look.dict.with({ Resources: resources }), look.data));
  change.edit(widget, { AP: (looks ?? dict({})).with({ N: made }) });
}

function listLook(font: FontUse, key: string, da: ReturnType<typeof parseDA>, info: PdfFieldInfo, height: number, width: number, pad: number, body: string[]): void {
  const size = da.size || 12;
  const line = size * 1.15;
  const options = info.options ?? [];
  const chosen = options.flatMap((o, i) => (info.values?.includes(o.value) ? [i] : []));
  const room = Math.max(1, Math.floor((height - pad * 2) / line));
  // The first chosen line is visible.
  const top = chosen.length && chosen[0] >= room ? Math.min(chosen[0], Math.max(0, options.length - room)) : 0;
  options.slice(top, top + room + 1).forEach((option, i) => {
    const y = height - pad - (i + 1) * line;
    if (chosen.includes(top + i)) body.push(`q 0.6 0.75686 0.8549 rg ${num(pad / 2)} ${num(y)} ${num(width - pad)} ${num(line)} re f Q`);
    const bytes = encodeWith(font, option.label.replace(/[\r\n]+/g, ' ')) ?? invalid(NEEDS_PICTURE);
    body.push(`BT ${da.rest || '0 g'} ${nameSource(key)} ${num(size)} Tf 1 0 0 1 ${num(pad)} ${num(y + size * 0.25)} Tm ${stringSource(bytes)} Tj ET`);
  });
}

// ===== OPS: FORM AND COMMENTS =====

const CHANGED_SINCE = 'This does not exist any more in the PDF.';

/** The object number of an id, when that object is on a page now. */
function idNumber(view: View, id: string): number {
  const num_ = Number.parseInt(id, 10);
  if (!Number.isInteger(num_) || view.id(num_) !== id) return invalid();
  return num_;
}
function pageOf(view: View, id: string): PageNode {
  const num_ = idNumber(view, id);
  return view.pages().find((page) => page.num === num_) ?? invalid(CHANGED_SINCE);
}
function annotOf(view: View, id: string): { num: number; page: PageNode; info: PdfAnnotInfo; dict: Dict } {
  const num_ = idNumber(view, id);
  const page = view.pages().find((p) => view.annots(p.num).includes(num_)) ?? invalid(CHANGED_SINCE);
  const info = readAnnot(view, num_) ?? invalid(CHANGED_SINCE);
  return { num: num_, page, info, dict: view.dict(view.object(num_))! };
}

function setField(change: Change, op: PdfOp & { kind: 'setField' }): void {
  const { view } = change;
  if (xfaReason(view)) blocked(xfaReason(view)!);
  const target = idNumber(view, op.id);
  const places = new Map<number, number>();
  for (const page of view.pages()) for (const id of view.annots(page.num)) if (id !== null) places.set(id, page.num);
  const field = fieldOf(view, target);
  if (!field || !field.widgets.some((w) => places.has(w) && !isHidden(view, w))) return invalid(CHANGED_SINCE);
  const info = readField(view, field, places);
  if (info.locked) blocked(info.locked);
  const { flags } = fieldType(view, field.num);
  for (const w of field.widgets) if (places.has(w)) change.touched.add(places.get(w)!);

  if (info.type === 'check' || info.type === 'radio') {
    if (typeof op.value !== 'boolean') return invalid();
    const box = field.widgets.includes(target) ? target : field.widgets[0];
    const state = onState(view, box);
    if (state === null) return blocked('This box has no picture for "checked" in the file.');
    if (!op.value && info.type === 'radio' && flags & BUTTON_KEEP_ONE) return blocked('One of these buttons has to stay chosen.');
    const isOn = (w: number): boolean => isName(view.at(view.dict(view.object(w)), 'AS'), onState(view, w) ?? 'Off') && view.dict(view.object(w))!.has('AS');
    if (isOn(box) === op.value && (info.value === state) === op.value) return;
    const value = name(op.value ? state : 'Off');
    change.edit(field.num, { V: value });
    for (const w of field.widgets) {
      // Buttons that stand for the same value go on together only when the form says so (check boxes: always).
      const same = onState(view, w) === state && (w === box || info.type === 'check' || (flags & BUTTON_UNISON) !== 0);
      change.edit(w, { AS: op.value && same ? value : name('Off') });
    }
    return;
  }

  const next: PdfFieldInfo = { ...info };
  let value: Obj;
  const extra: Record<string, Obj | undefined> = {};
  if (info.type === 'list') {
    if (!Array.isArray(op.value)) return invalid();
    const wanted = op.value;
    if (wanted.length > 1 && !info.multiple) return invalid('Only one entry of this list can be chosen.');
    const options = info.options ?? [];
    if (wanted.some((v) => !options.some((o) => o.value === v))) return invalid('This entry is not in the list.');
    const chosen = options.flatMap((o, i) => (wanted.includes(o.value) ? [i] : []));
    next.values = chosen.map((i) => options[i].value);
    if (JSON.stringify(next.values) === JSON.stringify(info.values)) return;
    value = next.values.length === 1 ? encodeText(next.values[0]) : next.values.map(encodeText);
    extra.I = chosen;
  } else {
    if (typeof op.value !== 'string') return invalid();
    const text = splitText(op.value);
    if (!info.multiline && text.includes('\n')) return invalid('This field takes only one line.');
    if (info.maxLength && [...text].length > info.maxLength) return invalid(`This field takes at most ${info.maxLength} characters.`);
    const at = info.options?.findIndex((o) => o.value === text) ?? -1;
    if (info.type === 'combo' && !info.custom && text !== '' && at < 0) return invalid('This entry is not in the list.');
    if (text === info.value) return;
    next.value = text;
    value = encodeText(text);
    if (info.type === 'combo') extra.I = at >= 0 ? [at] : undefined;
  }
  const picture = op.picture ? { ref: addPicture(change, op.picture.data).ref, width: op.picture.width, height: op.picture.height } : null;
  change.edit(field.num, { V: value, ...extra });
  for (const w of field.widgets) if (view.dict(view.object(w))) fieldLook(change, field, w, next, flags, picture);
}

const pdfDate = (ms: number): Str => new Str(`D:${new Date(ms).toISOString().replace(/[-:T]/g, '').slice(0, 14)}Z`);

/** Puts a new annotation on a page, over the others. */
function addAnnot(change: Change, page: PageNode, entries: Record<string, Obj | undefined>, look: Stream | null, stamp: PdfStamp, flags = 4): Ref {
  const ap = look ? dict({ N: change.add(look) }) : undefined;
  const id = Math.max(change.next, change.file.highest + 1);
  const date = stamp.date === undefined ? undefined : pdfDate(stamp.date);
  const ref = change.add(
    dict({
      Type: name('Annot'),
      ...entries,
      F: flags,
      P: change.view.ref(page.num),
      NM: new Str(`${OWN}${id}`),
      ...(stamp.author ? { T: encodeText(stamp.author) } : {}),
      CreationDate: date,
      M: date,
      AP: ap,
    }),
  );
  setAnnots(change, page.num, [...change.view.list(change.view.dict(change.view.object(page.num))?.raw('Annots')), ref]);
  return ref;
}

/** The list always goes into the page itself: a list object of its own could belong to two pages. */
function setAnnots(change: Change, page: number, list: Obj[]): void {
  change.edit(page, { Annots: list.length ? list : undefined });
  change.touched.add(page);
}

/** A box has to be seen: at least a point of it lies on the page. */
function checkOnPage(view: View, page: PageNode, rect: PdfRect): void {
  const box = view.pageBox(page);
  if (rect[2] < box[0] + 1 || rect[0] > box[2] - 1 || rect[3] < box[1] + 1 || rect[1] > box[3] - 1) invalid('This place is outside the page.');
}

function pictureLook(change: Change, data: Uint8Array, rect: PdfRect, angle: number): Stream {
  const picture = addPicture(change, data);
  const [width, height] = upright(rect, angle);
  return drawing(`q ${num(width)} 0 0 ${num(height)} 0 0 cm ${EXIF_MATRIX[picture.turn]} cm /Im0 Do Q`, [0, 0, width, height], { XObject: dict({ Im0: picture.ref }) }, rotation(angle));
}

const textDA = (key: string, size: number, color: PdfColor): Str => new Str(`/${key} ${num(size)} Tf ${rgb(color, 'rg')}`);
const MARKUP_NAMES = { highlight: 'Highlight', underline: 'Underline', strikeout: 'StrikeOut' } as const;

function addMarkup(change: Change, op: PdfOp & { kind: 'addMarkup' }): void {
  const opacity = op.opacity ?? 1;
  for (const part of [op, ...(op.more ?? [])]) {
    const page = pageOf(change.view, part.page);
    const { look, rect } = markupLook(op.style, part.quads, op.color, opacity);
    checkOnPage(change.view, page, rect);
    addAnnot(change, page, { Subtype: name(MARKUP_NAMES[op.style]), Rect: rect, QuadPoints: roundAll(part.quads), C: op.color, CA: opacity === 1 ? undefined : opacity, Contents: encodeText(op.text ?? '') }, look, op);
  }
}

function addText(change: Change, op: PdfOp & { kind: 'addText' }): void {
  if (!op.text.trim()) return;
  const page = pageOf(change.view, op.page);
  const key = fontKey(op.font ?? 'sans', !!op.bold, !!op.italic);
  const size = op.size ?? 12;
  const align = op.align ?? 'left';
  const angle = op.rotate ?? 0;
  const { look, rect } = textLook(change, { text: op.text, size, color: op.color, key, align }, op.rect, angle, op.picture);
  checkOnPage(change.view, page, rect);
  addAnnot(change, page, { Subtype: name('FreeText'), Rect: rect, Contents: encodeText(splitText(op.text)), DA: textDA(key, size, op.color), Q: ALIGN.indexOf(align), Border: [0, 0, 0], Rotate: angle || undefined }, look, op);
}

function addInk(change: Change, op: PdfOp & { kind: 'addInk' }): void {
  const page = pageOf(change.view, op.page);
  const opacity = op.opacity ?? 1;
  const { look, rect } = inkLook(op.paths, op.color, op.width, opacity);
  checkOnPage(change.view, page, rect);
  addAnnot(change, page, { Subtype: name('Ink'), Rect: rect, InkList: op.paths.map(roundAll), C: op.color, CA: opacity === 1 ? undefined : opacity, BS: dict({ W: op.width, S: name('S') }), Contents: encodeText(op.text ?? '') }, look, op);
}

function addImage(change: Change, op: PdfOp & { kind: 'addImage' }): void {
  const page = pageOf(change.view, op.page);
  checkOnPage(change.view, page, op.rect);
  const look = pictureLook(change, op.data, op.rect, op.rotate ?? 0);
  addAnnot(change, page, { Subtype: name('Stamp'), Rect: roundAll(op.rect), Contents: encodeText(op.text ?? ''), Rotate: op.rotate || undefined }, look, op);
}

function addNote(change: Change, op: PdfOp & { kind: 'addNote' }): void {
  const page = pageOf(change.view, op.page);
  const color = op.color ?? [1, 0.82, 0.2];
  const rect: PdfRect = [op.at[0], op.at[1] - 20, op.at[0] + 20, op.at[1]];
  checkOnPage(change.view, page, rect);
  // Flags: print; keeps its size and stands upright when the page is zoomed or turned.
  addAnnot(change, page, { Subtype: name('Text'), Rect: roundAll(rect), Name: name('Comment'), C: color, Contents: encodeText(splitText(op.text)) }, noteLook(color), op, 4 | 8 | 16);
}

/** An answer hangs on the first comment, also when it answers another answer. As in Acrobat it has no icon on the page (the hidden flag). */
function addReply(change: Change, op: PdfOp & { kind: 'addReply' }): void {
  if (!op.text.trim()) return;
  const { view } = change;
  let first = annotOf(view, op.id);
  const { page } = first;
  if (first.info.noReply) blocked('This cannot have an answer.');
  const list = new Set(view.annots(page.num));
  for (let i = 0; i < MAX_DEPTH; i++) {
    const to = first.dict.raw('IRT');
    if (!(to instanceof Ref) || first.info.grouped || !list.has(to.num) || !readAnnot(view, to.num)) break;
    first = annotOf(view, view.id(to.num));
  }
  addAnnot(change, page, { Subtype: name('Text'), Rect: first.info.rect, IRT: view.ref(first.num), RT: name('R'), Name: name('Comment'), Contents: encodeText(splitText(op.text)) }, null, op, 2 | 4 | 8 | 16);
}

function addShape(change: Change, op: PdfOp & { kind: 'addShape' }): void {
  const page = pageOf(change.view, op.page);
  const { entries, look, rect } = shapeParts(op.shape, op.points, op.color, op.width, op.opacity ?? 1, op.fill ?? null);
  checkOnPage(change.view, page, rect);
  addAnnot(change, page, { Subtype: name(SHAPE_NAMES[op.shape]), ...entries, Contents: encodeText(op.text ?? '') }, look, op);
}

/** The kinds of stamps every PDF program knows; any other text gets a name of its own. */
const stampName = (text: string): Name => name(({ APPROVED: 'Approved', DRAFT: 'Draft', CONFIDENTIAL: 'Confidential' } as Record<string, string>)[text.split('\n')[0].toUpperCase()] ?? 'FileStudioStamp');

function addStamp(change: Change, op: PdfOp & { kind: 'addStamp' }): void {
  const page = pageOf(change.view, op.page);
  const angle = op.rotate ?? 0;
  const { look, width, height } = stampLook(change, op.text, op.color, angle, op.picture);
  addAnnot(change, page, { Subtype: name('Stamp'), Rect: stampRect(change.view, page, op.at, width, height, angle), Name: stampName(op.text), C: op.color, Contents: encodeText(op.text), Rotate: angle || undefined }, look, op);
}

/** Where a link goes. A page is shown from its top, with the zoom the reader has. */
function linkTarget(view: View, { href, to }: { href?: string; to?: string }): Record<string, Obj | undefined> {
  if (to === undefined) return { A: dict({ S: name('URI'), URI: new Str(href!) }), Dest: undefined };
  const page = pageOf(view, to);
  const [x1, y1, x2, y2] = view.pageBox(page);
  const angle = view.pageRotate(page);
  return { A: undefined, Dest: [view.ref(page.num), name('XYZ'), angle === 180 || angle === 270 ? x2 : x1, angle === 90 || angle === 180 ? y1 : y2, null] };
}

function addLink(change: Change, op: PdfOp & { kind: 'addLink' }): void {
  const page = pageOf(change.view, op.page);
  checkOnPage(change.view, page, op.rect);
  addAnnot(change, page, { Subtype: name('Link'), Rect: roundAll(op.rect), QuadPoints: op.quads && roundAll(op.quads), Border: [0, 0, 0], H: name('I'), ...linkTarget(change.view, op) }, null, op);
}

function changeAnnot(change: Change, op: PdfOp & { kind: 'changeAnnot' }): void {
  const { num: id, page, info, dict: old } = annotOf(change.view, op.id);
  const needs = (action: PdfAnnotAction, ...values: unknown[]): boolean => {
    if (values.every((v) => v === undefined)) return false;
    if (!info.can.includes(action)) blocked('This comment was made by another program or is locked. FileStudio cannot change this part of it.');
    return true;
  };
  const text = op.text === undefined ? undefined : splitText(op.text);
  const newText = needs('text', text) && text !== info.text;
  const styled = needs('style', op.color, op.opacity, op.width, op.size, op.font, op.bold, op.italic, op.align, op.fill);
  const sized = needs('resize', op.rect, op.points);
  const color = op.color ?? info.color ?? ([0, 0, 0] as PdfColor);
  const opacity = op.opacity ?? info.opacity ?? 1;
  const set: Record<string, Obj | undefined> = {};
  let look: Stream | undefined;
  if (newText) Object.assign(set, { Contents: encodeText(text!), RC: undefined });
  if (needs('text', op.author)) {
    if (!info.own || info.type !== 'note') return blocked('This comment was made by another program. FileStudio does not change the name on it.');
    if (op.author !== (info.author ?? '')) set.T = op.author ? encodeText(op.author) : undefined;
  }

  if (info.type === 'text') {
    const next = {
      text: text ?? info.text,
      size: op.size ?? info.size!,
      color,
      key: fontKey(op.font ?? info.font!, op.bold ?? info.bold!, op.italic ?? info.italic!),
      align: op.align ?? info.align!,
    };
    if (newText && !next.text.trim()) return deleteAnnots(change, [op.id]);
    const same = !newText && next.size === info.size && next.align === info.align && next.color.every((c, i) => c === info.color![i]) && next.key === fontKey(info.font!, info.bold!, info.italic!);
    if (same && !sized) return;
    const made = textLook(change, next, op.rect ?? info.rect, info.rotate ?? 0, op.picture);
    look = made.look;
    Object.assign(set, { Rect: made.rect, DA: textDA(next.key, next.size, color), Q: ALIGN.indexOf(next.align) });
  } else if (MARKUP.includes(info.type) && styled) {
    if (!info.quads) return blocked('This comment does not say which text it marks.');
    const made = markupLook(info.type, info.quads, color, opacity);
    look = made.look;
    Object.assign(set, { Rect: made.rect, C: color, CA: opacity === 1 ? undefined : opacity });
  } else if (info.type === 'ink' && (styled || sized)) {
    const width = op.width ?? info.width!;
    let paths = info.paths!;
    if (op.rect) {
      // The line keeps its width: only the points are moved and stretched.
      const [pad, newPad] = [info.width! / 2 + 0.5, width / 2 + 0.5];
      const [a, b] = [info.rect, op.rect];
      const map = (v: number, lo: 0 | 1): number => {
        const [from, to] = [a[lo + 2] - a[lo] - pad * 2, b[lo + 2] - b[lo] - newPad * 2];
        return from > 0.01 ? b[lo] + newPad + ((v - a[lo] - pad) * Math.max(0, to)) / from : (b[lo] + b[lo + 2]) / 2;
      };
      paths = paths.map((p) => p.map((v, i) => map(v, (i % 2) as 0 | 1)));
    }
    const made = inkLook(paths, color, width, opacity);
    look = made.look;
    Object.assign(set, { Rect: made.rect, InkList: paths.map(roundAll), C: color, CA: opacity === 1 ? undefined : opacity, BS: dict({ W: width, S: name('S') }) });
  } else if (isShape(info.type) && (styled || sized)) {
    const straight = SHAPE_NAMES[info.type] === 'Line';
    if (straight ? op.rect : op.points) return invalid();
    const made = shapeParts(info.type, straight ? (op.points ?? info.points ?? invalid()) : (op.rect ?? info.rect), color, op.width ?? info.width!, opacity, op.fill === undefined ? (info.fill ?? null) : op.fill);
    look = made.look;
    Object.assign(set, made.entries);
  } else if (info.type === 'stamp' && (newText || styled)) {
    const next = text ?? info.text;
    const angle = info.rotate ?? 0;
    checkStampText(next);
    const made = stampLook(change, next, color, angle, op.picture);
    look = made.look;
    set.C = color;
    if (newText) {
      // The new text gets the size the old one had on the page.
      const { view } = change;
      const oldBox = view.rect(view.dict(view.dict(old.raw('AP'))?.raw('N'))?.raw('BBox'));
      const k = oldBox ? upright(info.rect, angle)[1] / Math.max(1, oldBox[3] - oldBox[1]) : 1;
      const [x1, y1, x2, y2] = info.rect;
      Object.assign(set, { Name: stampName(next), Rect: stampRect(view, page, [(x1 + x2) / 2, (y1 + y2) / 2], made.width * k, made.height * k, angle) });
    }
  } else if ((info.type === 'image' || info.type === 'stamp') && op.rect) {
    // A viewer stretches the picture into its box.
    set.Rect = roundAll(op.rect);
  } else if (info.type === 'link') {
    if (needs('link', op.href, op.to)) Object.assign(set, linkTarget(change.view, op));
    if (op.rect) Object.assign(set, { Rect: roundAll(op.rect), QuadPoints: undefined });
  } else if (info.type === 'note' && op.color) {
    look = noteLook(color);
    set.C = color;
  }
  if (!Object.keys(set).length) return;
  if (set.Rect) checkOnPage(change.view, page, set.Rect as PdfRect);
  if (Object.entries(set).every(([key, value]) => source(value ?? null) === source(change.view.value(old.raw(key))))) return;
  if (look) set.AP = dict({ N: change.add(look) });
  if (op.date !== undefined) set.M = pdfDate(op.date);
  change.edit(id, set);
  change.touched.add(page.num);
}

function moveAnnots(change: Change, ids: string[], dx: number, dy: number): void {
  if (!dx && !dy) return;
  for (const id of ids) {
    const { view } = change;
    const { num: id_, page, info, dict: old } = annotOf(view, id);
    if (!info.can.includes('move')) blocked(MARKUP.includes(info.type) ? 'A mark on text stays with its text.' : 'This comment is locked.');
    const moved = (values: number[]): number[] => values.map((v, i) => round(v + (i % 2 ? dy : dx)));
    const rect = moved(info.rect) as PdfRect;
    checkOnPage(view, page, rect);
    const set: Record<string, Obj | undefined> = { Rect: rect };
    for (const key of ['L', 'CL', 'Vertices', 'QuadPoints']) {
      const points = view.numbers(old.raw(key));
      if (points) set[key] = moved(points);
    }
    if (old.has('InkList')) set.InkList = view.list(old.raw('InkList')).map((path) => moved(view.numbers(path) ?? []));
    change.edit(id_, set);
    change.touched.add(page.num);
  }
}

function deleteAnnots(change: Change, ids: string[]): void {
  for (const id of ids) {
    const { view } = change;
    const num_ = idNumber(view, id);
    const page = view.pages().find((p) => view.annots(p.num).includes(num_));
    if (!page && ids.length > 1) continue; // an answer that went with its comment
    if (!annotOf(view, id).info.can.includes('delete')) blocked('This comment is locked.');
    // Its answers and its window go with it.
    const gone = new Set([num_]);
    const list = view.list(view.dict(view.object(page!.num))?.raw('Annots'));
    for (let size = 0; size !== gone.size; ) {
      size = gone.size;
      for (const item of list) {
        if (!(item instanceof Ref)) continue;
        const a = view.dict(item);
        for (const key of ['IRT', 'Parent']) {
          const to = a?.raw(key);
          if (to instanceof Ref && gone.has(to.num) && (key === 'IRT' || isName(view.at(a, 'Subtype'), 'Popup'))) gone.add(item.num);
        }
      }
    }
    setAnnots(change, page!.num, list.filter((item) => !(item instanceof Ref && gone.has(item.num))));
  }
}

// ===== OPS: PAGES =====

function xfaReason(view: View): string | undefined {
  const form = view.dict(view.root().dict.raw('AcroForm'));
  return form?.has('XFA') ? 'This PDF has an XFA form (Adobe LiveCycle). FileStudio cannot change it without damage.' : undefined;
}

/** The objects of the named pages, each once. */
function pagesOf(view: View, ids: string[]): PageNode[] {
  const nodes = new Map(view.pages().map((page) => [view.id(page.num), page]));
  return [...new Set(ids)].map((id) => nodes.get(id) ?? invalid(CHANGED_SINCE));
}

function checkPages(view: View): void {
  const reason = xfaReason(view);
  if (reason) blocked(reason);
}

function rotatePages(change: Change, ids: string[], by: number): void {
  checkPages(change.view);
  for (const page of pagesOf(change.view, ids)) {
    change.edit(page.num, { Rotate: (change.view.pageRotate(page) + by) % 360 });
    change.touched.add(page.num);
  }
  change.pagesChanged = true;
}

/** Runs `move`, then writes the page labels so that every page keeps its own name (they are stored by position). */
function keepLabels(change: Change, move: () => void): void {
  const labels = readLabels(change.view);
  move();
  change.pagesChanged = true;
  if (!labels) return;
  const names = change.view.pages().map((page, i) => labels.get(page.num) ?? { style: 'D', prefix: '', value: i + 1 });
  change.edit(change.view.root().num, { PageLabels: labelTree(names) });
}

/** The page labels as the file stores them: where a new row of names starts. */
function labelTree(names: { style?: string; prefix: string; value: number }[]): Dict {
  const nums: Obj[] = [];
  let last: (typeof names)[number] | undefined;
  names.forEach((label, i) => {
    if (!last || last.style !== label.style || last.prefix !== label.prefix || (label.style !== undefined && last.value + 1 !== label.value)) {
      nums.push(i, dict({ S: label.style === undefined ? undefined : name(label.style), P: label.prefix ? encodeText(label.prefix) : undefined, St: label.value === 1 ? undefined : label.value }));
    }
    last = label;
  });
  return dict({ Nums: nums });
}

/** Sets /Count of every page tree node to the real number of pages. */
function recount(change: Change): void {
  const { view } = change;
  const count = (id: number): number => {
    const node = view.dict(view.object(id));
    if (!node?.has('Kids')) return 1;
    const sum = view.list(node.raw('Kids')).reduce<number>((total, kid) => total + (kid instanceof Ref ? count(kid.num) : 0), 0);
    if (view.number(node.raw('Count'), -1) !== sum) change.edit(id, { Count: sum });
    return sum;
  };
  count((view.root().dict.raw('Pages') as Ref).num);
}

/** Takes pages out of the tree; a node of the tree that is empty now goes too. */
function takeOut(change: Change, pages: PageNode[]): void {
  let gone = new Map<number, Set<number>>();
  const add = (to: Map<number, Set<number>>, parent: number, child: number): void => void (to.get(parent) ?? to.set(parent, new Set()).get(parent)!).add(child);
  for (const page of pages) add(gone, page.parent, page.num);
  while (gone.size) {
    const next = new Map<number, Set<number>>();
    for (const [parent, children] of gone) {
      const node = change.view.dict(change.view.object(parent))!;
      const kids = change.view.list(node.raw('Kids')).filter((kid) => !(kid instanceof Ref && children.has(kid.num)));
      change.edit(parent, { Kids: kids });
      const above = node.raw('Parent');
      if (!kids.length && above instanceof Ref) add(next, above.num, parent);
    }
    gone = next;
  }
  recount(change);
}

/** Puts pages into the tree in front of `before` (or at the end). They get the values they had where they came from. */
function putIn(change: Change, pages: PageNode[], before: PageNode | null): void {
  const { view } = change;
  const all = view.pages();
  const next = before ?? all[all.length - 1];
  const parent = next.parent;
  const kids = view.list(view.dict(view.object(parent))?.raw('Kids'));
  const at = kids.findIndex((kid) => kid instanceof Ref && kid.num === next.num) + (before ? 0 : 1);
  const above = next.inherited;
  for (const page of pages) {
    const own = view.dict(view.object(page.num))!;
    const set: Record<string, Obj | undefined> = { Parent: view.ref(parent) };
    if (page.parent !== parent) {
      for (const key of INHERITED) {
        if (own.has(key)) continue;
        if (page.inherited[key] !== undefined) set[key] = page.inherited[key];
        else if (above[key] !== undefined) set[key] = key === 'Rotate' ? 0 : key === 'Resources' ? dict({}) : view.pageBox(page);
      }
    }
    change.edit(page.num, set);
  }
  change.edit(parent, { Kids: [...kids.slice(0, at), ...pages.map((page) => change.view.ref(page.num)), ...kids.slice(at)] });
  recount(change);
}

function deletePages(change: Change, ids: string[]): void {
  checkPages(change.view);
  const gone = pagesOf(change.view, ids);
  if (gone.length >= change.view.pages().length) blocked('A PDF needs at least one page.');
  const boxes = new Set(gone.flatMap((page) => change.view.annots(page.num)));
  keepLabels(change, () => takeOut(change, gone));
  // The fields FileStudio made there leave the form, so that their names are free again.
  const { view } = change;
  const { num: root, dict: catalog } = view.root();
  const form = view.dict(catalog.raw('AcroForm'));
  const fields = view.list(form?.raw('Fields'));
  const left = fields.filter((ref) => !(ref instanceof Ref && boxes.has(ref.num) && isOwnField(view, { num: ref.num, widgets: [ref.num] })));
  if (left.length < fields.length) change.edit(root, { AcroForm: form!.with({ Fields: left }) });
}

function movePages(change: Change, ids: string[], before: string | null): void {
  const { view } = change;
  checkPages(view);
  const wanted = new Set(pagesOf(view, ids).map((page) => page.num));
  const order = view.pages();
  let at = before === null ? order.length : order.indexOf(pageOf(view, before));
  while (at < order.length && wanted.has(order[at].num)) at++;
  const moved = order.filter((page) => wanted.has(page.num));
  const rest = order.filter((page) => !wanted.has(page.num));
  const target = order[at];
  const slot = target ? rest.indexOf(target) : rest.length;
  const result = [...rest.slice(0, slot), ...moved, ...rest.slice(slot)];
  if (result.every((page, i) => page === order[i])) return;
  keepLabels(change, () => {
    takeOut(change, moved);
    putIn(change, moved, target ? change.view.pages().find((p) => p.num === target.num)! : null);
  });
}

/** Links and bookmarks that give their page as a number, each with its new keys: the page itself. */
function numberedLinks(view: View): [id: number, keys: Record<string, Obj>][] {
  const find = destinations(view);
  const out: [number, Record<string, Obj>][] = [];
  const look = (id: number): void => {
    const d = view.dict(view.object(id));
    const action = view.dict(d?.raw('A'));
    const goTo = isName(view.at(action, 'S'), 'GoTo') ? action : null;
    const raw = d?.raw('Dest') ?? goTo?.raw('D');
    const [page, ...place] = (raw === undefined ? null : find(raw)) ?? [];
    const target = typeof page === 'number' ? pageNumber(view, page) : undefined;
    if (target === undefined) return;
    const to = [view.ref(target), ...place];
    out.push([id, d!.has('Dest') ? { Dest: to } : { A: goTo!.with({ D: to }) }]);
  };
  for (const page of view.pages()) for (const id of view.annots(page.num)) if (id !== null && isName(view.at(view.dict(view.object(id)), 'Subtype'), 'Link')) look(id);
  try {
    allMarks(readMarks(view)).forEach(look);
  } catch (err) {
    if (!(err instanceof Damaged)) throw err;
  }
  return out;
}

/** Before pages get other places: a link to "page 3" must not go to another page afterwards. */
function pinLinks(change: Change): void {
  const { file } = change;
  file.numbered ??= numberedLinks(new View(file, new Map())).length > 0; // (an edit adds none)
  if (file.numbered) for (const [id, keys] of numberedLinks(change.view)) change.edit(id, keys);
}

// ----- pages of another file, and pages as a new file -----

interface Sink {
  /** Reserves a number for an object that is written later. */
  reserve(): Ref;
  fill(ref: Ref, value: Obj): void;
}

interface Copied {
  pages: Ref[];
  /** The top fields of the form boxes on the pages. */
  fields: { ref: Ref; name: string; dict: Dict }[];
  /** Layers used by the pages; `off` = hidden in the source. */
  layers: { ref: Ref; off: boolean }[];
}

/** What draws with the resources of a page: its content, and the looks of its comments and fields that have none of their own. */
function pageDrawings(view: View, page: Dict): Obj[] {
  const looks = view.list(page.raw('Annots')).flatMap((item) => {
    const look = view.at(view.dict(view.dict(item)?.raw('AP')), 'N');
    return look instanceof Dict ? [...look.map.values()] : [look];
  });
  const content = view.value(page.raw('Contents'));
  return [...(Array.isArray(content) ? content : [content]), ...looks.filter((look) => view.dict(look)?.has('Resources') === false)];
}

const RESOURCE_KINDS = ['XObject', 'Font', 'ExtGState', 'Pattern', 'Shading', 'Properties', 'ColorSpace'];
/** Used without being named: they say what plain grey, RGB and CMYK look like. */
const DEFAULT_SPACES = ['DefaultGray', 'DefaultRGB', 'DefaultCMYK'].map((key) => ['ColorSpace', key]);
const USED_BY: Record<string, string> = { Do: 'XObject', Tf: 'Font', gs: 'ExtGState', scn: 'Pattern', SCN: 'Pattern', sh: 'Shading', BDC: 'Properties', DP: 'Properties', cs: 'ColorSpace', CS: 'ColorSpace' };

/** What the drawing commands of one copy name. `left`: how many names are still read: a small hostile file can unpack to very many. */
interface Drawn {
  known: Map<Obj, string[][] | null>;
  left: number;
}

/** The names in drawing commands, each with the kind of thing it stands for there; '' = not sure. null: cannot be read. */
function drawnNames(view: View, stream: Obj, seen: Drawn): string[][] | null {
  const known = seen.known.get(stream);
  if (known !== undefined) return known;
  let data: Buffer | null = null;
  try {
    if (stream instanceof Stream) data = unpack(stream, (value) => view.value(value), 64 * 1024 * 1024);
  } catch (err) {
    if (!(err instanceof Damaged)) throw err;
  }
  const names = new Map<string, string[]>();
  // (numbers and comments can stand between the name and its command; the command can stand in the next part of the page)
  for (const [, text, command] of data?.toString('latin1').matchAll(/\/([^\s\0()<>[\]{}/%]+)(?:[\s\0]+[-+.\d]+|[\s\0]*%[^\r\n]*){0,40}[\s\0]*(Do|Tf|gs|scn|SCN|sh|BDC|DP|cs|CS|$)?/g) ?? []) {
    if (--seen.left < 0) blocked('These pages have too many drawing commands. FileStudio cannot copy them.');
    // (no command: it can be the colour space of a picture that stands between the commands)
    const kind = command === undefined ? 'ColorSpace' : USED_BY[command] ?? '';
    if (!names.has(`${kind}/${text}`)) names.set(`${kind}/${text}`, [kind, text.replace(/#([\da-f]{2})/gi, (_, hex: string) => String.fromCharCode(parseInt(hex, 16)))]);
  }
  const found = data && [...names.values()];
  seen.known.set(stream, found);
  return found;
}

/** Many programs write one list of pictures, fonts, colours, ... for all pages: only those that `drawings` name come along. All of them when that is not sure. */
function usedResources(view: View, owner: Dict, drawings: Obj[], seen: Drawn): Dict {
  const resources = view.dict(owner.raw('Resources'));
  const lists = RESOURCE_KINDS.flatMap((kind) => {
    const list = view.dict(resources?.raw(kind));
    return list?.map.size ? [{ kind, list, used: new Map<string, Obj>() }] : [];
  });
  if (!resources || !lists.length) return owner;
  /** What draws with these resources too, because it has none of its own. */
  const borrowers = (kind: string, value: Obj): Obj[] => {
    const d = view.dict(value);
    if (kind === 'ExtGState') {
      const mask = view.dict(d?.raw('SMask'))?.raw('G');
      return view.dict(mask)?.has('Resources') === false ? [mask!] : [];
    }
    if (!d || d.has('Resources')) return [];
    if (kind === 'Font') return isName(view.at(d, 'Subtype'), 'Type3') ? [...(view.dict(d.raw('CharProcs'))?.map.values() ?? [])] : [];
    return (kind === 'XObject' && isName(view.at(d, 'Subtype'), 'Form')) || (kind === 'Pattern' && view.value(value) instanceof Stream) ? [value] : [];
  };
  /** The names in a colour space stand for others of the list; pdf.js also finds the one of a picture or a pattern there. */
  const read = new Set<Obj>();
  const spaceNames = (value: Obj | undefined, depth = 0): string[][] => {
    const found = view.value(value);
    if (found instanceof Name) return [['ColorSpace', found.name]];
    if (!Array.isArray(found) || depth > 8 || read.has(found)) return [];
    read.add(found);
    return found.flatMap((item) => spaceNames(item, depth + 1));
  };
  const spacesOf = (kind: string, value: Obj): string[][] => {
    if (kind === 'ColorSpace') return spaceNames(value);
    const d = ['XObject', 'Pattern', 'Shading'].includes(kind) ? view.dict(value) : null;
    return d ? [d, view.dict(d.raw('Shading')), view.dict(d.raw('Group'))].flatMap((from) => [...spaceNames(from?.raw('ColorSpace')), ...spaceNames(from?.raw('CS'))]) : [];
  };
  const queue = [...drawings];
  const use = (names: string[][]): void => {
    const left = [...names];
    while (left.length) {
      const [as, key] = left.pop()!;
      for (const { kind, list, used } of lists) {
        if ((as && as !== kind) || used.has(key) || !list.has(key)) continue;
        const value = list.raw(key)!;
        used.set(key, value);
        queue.push(...borrowers(kind, value));
        left.push(...spacesOf(kind, value));
      }
    }
  };
  use(DEFAULT_SPACES);
  while (queue.length) {
    const stream = view.value(queue.pop());
    if (stream === null) continue;
    const names = drawnNames(view, stream, seen);
    if (!names) return owner;
    use(names);
  }
  return owner.with({ Resources: resources.with(Object.fromEntries(lists.map(({ kind, used }) => [kind, new Dict(used)]))) });
}

/**
 * Copies pages with everything they use. What leads out of them (other pages, the outline, articles, the structure tree, names of other fields) is cut off.
 * `share`: the copies stay in the same file, so only comments and form fields are copied; both pages use the same content, fonts and pictures.
 */
function copyPages(view: View, pages: PageNode[], sink: Sink, onYield?: () => void, share = false): Copied {
  const map = new Map<number, Ref>();
  const queue: number[] = [];
  const every = new Set(view.pages().map((page) => page.num));
  for (const page of pages) map.set(page.num, sink.reserve());

  // Of a field only the boxes on these pages come along.
  const keep = new Set<number>();
  const tops = new Set<number>();
  for (const page of pages) {
    for (const id of view.annots(page.num)) {
      if (id === null || !isName(view.at(view.dict(view.object(id)), 'Subtype'), 'Widget')) continue;
      let node = id;
      for (let i = 0; i < MAX_DEPTH; i++) {
        keep.add(node);
        const parent = view.dict(view.object(node))?.raw('Parent');
        if (!(parent instanceof Ref)) break;
        node = parent.num;
      }
      tops.add(node);
    }
  }
  const own = new Set(keep);
  for (const id of pages.flatMap((page) => view.annots(page.num))) {
    if (id === null) continue;
    own.add(id);
    const popup = view.dict(view.object(id))?.raw('Popup');
    if (popup instanceof Ref) own.add(popup.num);
  }
  /** A comment or form field. A button can name those of other pages (reset, hide), also of a page that is deleted. */
  const isBox = (d: Dict): boolean => (d.has('Subtype') && d.has('Rect')) || d.has('FT') || (d.has('T') && d.has('Kids'));
  const layers = new Map<number, Ref>();
  const find = destinations(view);
  const seen: Drawn = { known: new Map(), left: 20_000_000 };
  const names = new Set([...keep].map((id) => fieldName(view, id)));
  /** A list that many buttons share stays one object, or a small file would get very large. */
  const once = (raw: Obj, make: () => Obj[], finish: (list: Obj[]) => Obj = (list) => copy(list)): Obj => {
    if (!(raw instanceof Ref)) return make();
    if (!map.has(raw.num)) {
      const ref = sink.reserve();
      map.set(raw.num, ref);
      sink.fill(ref, finish(make()));
    }
    return raw;
  };
  /** Names of fields in a button: without those that stay behind. */
  const known = (value: Obj, list = false): Obj => {
    const found = view.value(value);
    return list && Array.isArray(found) ? once(value, () => found.map((item) => known(item))) : found instanceof Str && !names.has(decodeText(found)) ? null : value;
  };
  const late: (() => void)[] = [];

  const comes = (ref: Obj | undefined): boolean => ref instanceof Ref && own.has(ref.num);
  const clean = (d: Dict): Dict => {
    const action = view.at(d, 'S');
    if (isName(view.at(d, 'Subtype'), 'Link')) return link(d);
    if (isName(view.at(d, 'Subtype'), 'Type3')) return usedResources(view, d, [...(view.dict(d.raw('CharProcs'))?.map.values() ?? [])], seen);
    if (isName(action, 'GoTo')) return d.with({ D: inside(d.raw('D')), SD: undefined });
    if (isName(action, 'Thread')) return d.with({ D: undefined, B: undefined });
    if (isName(action, 'GoToDp')) return d.with({ Dp: undefined });
    if (isName(action, 'GoToE')) return d.with({ T: undefined }); // (a file inside this one)
    if (isName(action, 'Movie') && !comes(d.raw('Annotation'))) return d.with({ Annotation: undefined, T: undefined });
    if (isName(action, 'Rendition') && d.has('AN') && !comes(d.raw('AN'))) return d.with({ AN: undefined, R: undefined });
    if (isName(action, 'RichMediaExecute') && !comes(d.raw('TA'))) return d.with({ TA: undefined, TI: undefined, CMD: undefined });
    if (isName(view.at(d, 'Type'), 'SigFieldLock')) return d.has('Fields') ? d.with({ Fields: known(d.raw('Fields')!, true) }) : d;
    if (isName(action, 'ResetForm') || isName(action, 'SubmitForm')) return d.has('Fields') ? d.with({ Fields: known(d.raw('Fields')!, true) }) : d;
    if (isName(action, 'Hide')) return d.has('T') ? d.with({ T: known(d.raw('T')!, true) }) : d;
    return d;
  };
  const copy = (value: Obj, depth = 0): Obj => {
    if (depth > MAX_DEPTH) throw new Damaged('nested too deeply');
    if (value instanceof Ref) {
      const known = map.get(value.num);
      if (known) return known;
      if (share && !own.has(value.num)) return value;
      if (every.has(value.num)) return null; // a page that does not come along
      const target = view.object(value.num);
      if (target === null) return null;
      const type = target instanceof Dict ? target.raw('Type') : undefined;
      if (target instanceof Dict && !own.has(value.num) && isBox(target)) return null;
      if (isName(type, 'Page') || isName(type, 'Pages') || isName(type, 'Catalog') || isName(type, 'StructElem') || isName(type, 'StructTreeRoot')) return null;
      const above = target instanceof Dict ? view.dict(target.raw('Parent')) : null;
      if (above?.has('Kids') && above.has('Count')) return null; // a deleted page without its type
      const ref = sink.reserve();
      map.set(value.num, ref);
      if (isName(type, 'OCG')) layers.set(value.num, ref);
      queue.push(value.num);
      return ref;
    }
    if (Array.isArray(value)) return value.map((item) => copy(item, depth + 1));
    if (value instanceof Dict) {
      const out = new Dict();
      if (!share && isName(view.at(value, 'S'), 'SetOCGState')) {
        // Only layers that the pages themselves use: known at the end.
        const raw = value.raw('State') ?? null;
        const state = once(raw, () => {
          const list: Obj[] = [];
          late.push(() => view.list(raw).forEach((item) => {
            const to = item instanceof Ref ? map.get(item.num) ?? null : item;
            if (to !== null) list.push(to);
          }));
          return list;
        }, (list) => list);
        value = value.with({ State: undefined });
        out.map.set('State', state instanceof Ref ? map.get(state.num)! : state);
      }
      // (the private data of a program can hold the whole document: Illustrator)
      for (const [key, item] of (share ? value : clean(value)).map) if (key !== 'StructParent' && key !== 'StructParents' && (share || key !== 'PieceInfo')) out.map.set(key, copy(item, depth + 1));
      return out;
    }
    return value;
  };
  /** The place a link or button goes to, when its page comes along. */
  const inside = (raw: Obj | undefined): Obj[] | undefined => {
    const [page, ...place] = (raw === undefined ? null : find(raw)) ?? [];
    const target = pageNumber(view, page);
    return target !== undefined && map.has(target) ? [view.ref(target), ...place] : undefined;
  };
  const link = (d: Dict): Dict => {
    // A link by name would need the list of names of the old file.
    const action = view.dict(d.raw('A'));
    const goTo = action && isName(view.at(action, 'S'), 'GoTo') ? action : null;
    const raw = d.raw('Dest') ?? goTo?.raw('D');
    if (raw === undefined) return d;
    return d.with({ Dest: inside(raw), ...(goTo ? { A: undefined } : {}) });
  };
  const object = (id: number): Obj => {
    const value = view.object(id);
    if (value instanceof Stream) return new Stream(copy(share ? value.dict : usedResources(view, value.dict, [value], seen)) as Dict, value.data);
    if (!(value instanceof Dict)) return copy(value);
    let d = value;
    if (keep.has(id) && d.has('Kids')) {
      const kids = view.list(d.raw('Kids'));
      const stays = (kid: Obj | undefined): boolean => kid instanceof Ref && keep.has(kid.num);
      const left = kids.filter(stays);
      if (!share && left.length < kids.length && isName(fieldValue(view, id, 'FT'), 'Btn')) {
        // A radio button: one text for each box. (the boxes name them by their place in the list)
        if (d.has('Opt')) d = d.with({ Opt: view.list(d.raw('Opt')).map((text, i) => (stays(kids[i]) ? text : new Str(''))) });
        // The chosen box can be one that does not come along: its name is the answer.
        const states = new Set(left.flatMap((kid) => {
          const shown = view.at(view.dict(kid), 'AS');
          return [...(view.dict(view.dict(view.dict(kid)?.raw('AP'))?.raw('N'))?.map.keys() ?? []), ...(shown instanceof Name ? [shown.name] : [])];
        }));
        for (const key of ['V', 'DV']) {
          const chosen = view.at(d, key);
          if (chosen instanceof Name && !states.has(chosen.name)) d = d.with({ [key]: name('Off') });
        }
      }
      d = d.with({ Kids: left });
    }
    return copy(d);
  };
  for (const page of pages) {
    let d = view.dict(view.object(page.num))!;
    const set: Record<string, Obj | undefined> = { Parent: undefined, B: undefined, DPart: undefined };
    for (const key of INHERITED) if (!d.has(key) && page.inherited[key] !== undefined) set[key] = page.inherited[key];
    if (share && d.has('Annots')) set.Annots = view.list(d.raw('Annots')); // (the list can be an object of its own)
    d = d.with(set);
    if (!share) d = usedResources(view, d, pageDrawings(view, d), seen);
    sink.fill(map.get(page.num)!, copy(d));
  }
  while (queue.length) {
    const id = queue.pop()!;
    onYield?.();
    sink.fill(map.get(id)!, object(id));
  }
  for (const fn of late) fn();
  const fields = [...tops].flatMap((id) => {
    const ref = map.get(id);
    const d = view.dict(view.object(id));
    return ref && d ? [{ ref, name: decodeText(view.at(d, 'T')), dict: d }] : [];
  });
  const layerConfig = view.dict(view.dict(view.root().dict.raw('OCProperties'))?.raw('D'));
  const hidden = new Set(view.list(layerConfig?.raw('OFF')).flatMap((ref) => (ref instanceof Ref ? [ref.num] : [])));
  const shown = new Set(view.list(layerConfig?.raw('ON')).flatMap((ref) => (ref instanceof Ref ? [ref.num] : [])));
  const base = isName(view.at(layerConfig, 'BaseState'), 'OFF');
  return { pages: pages.map((page) => map.get(page.num)!), fields, layers: [...layers].map(([id, ref]) => ({ ref, off: hidden.has(id) || (base && !shown.has(id)) })) };
}

/** Adds the copied fields and layers to the catalog entries of the file they are in now. */
function catalogWith(view: View | null, root: Dict, from: View, copied: Copied, copyValue: (value: Obj) => Obj): Record<string, Obj | undefined> {
  const set: Record<string, Obj | undefined> = {};
  if (copied.fields.length) {
    const old = view?.dict(root.raw('AcroForm')) ?? dict({});
    const source_ = from.dict(from.root().dict.raw('AcroForm'));
    const list = (key: string): Obj[] => view?.list(old.raw(key)) ?? [];
    const own = view?.dict(old.raw('DR')) ?? null;
    const other = from.dict(source_?.raw('DR'));
    const fonts = view?.dict(own?.raw('Font')) ?? dict({});
    const more: Record<string, Obj | undefined> = {};
    for (const [key, value] of from.dict(other?.raw('Font'))?.map ?? []) if (!fonts.has(key) && !isName(from.at(from.dict(value), 'Subtype'), 'Type3')) more[key] = copyValue(value);
    set.AcroForm = old.with({
      Fields: [...list('Fields'), ...copied.fields.map((field) => field.ref)],
      DR: (own ?? dict({})).with({ Font: fonts.with(more) }),
      ...(old.has('DA') || !source_?.has('DA') ? {} : { DA: from.at(source_, 'DA') }),
      ...(from.at(source_, 'NeedAppearances') !== true ? {} : { NeedAppearances: true }),
    });
  }
  if (copied.layers.length) {
    const old = view?.dict(root.raw('OCProperties')) ?? dict({ D: dict({}) });
    const config = (view ? view.dict(old.raw('D')) : null) ?? dict({});
    const refs = copied.layers.map((layer) => layer.ref);
    const off = copied.layers.filter((layer) => layer.off).map((layer) => layer.ref);
    set.OCProperties = old.with({
      OCGs: [...(view?.list(old.raw('OCGs')) ?? []), ...refs],
      D: config.with({ OFF: [...(view?.list(config.raw('OFF')) ?? []), ...off], ON: [...(view?.list(config.raw('ON')) ?? []), ...copied.layers.filter((layer) => !layer.off).map((layer) => layer.ref)] }),
    });
  }
  return set;
}

/** Opens a PDF whose pages go into this one. The same files are refused as for editing. */
function openOther(data: Uint8Array, title: string): View {
  try {
    const view = openView(data);
    checkPages(view);
    return view;
  } catch (err) {
    if (err instanceof EngineRefusal) return blocked(err instanceof Damaged ? `${title} has errors in its structure. Its pages cannot be inserted.` : `${title}: ${err.message}`);
    throw err;
  }
}

function insertPages(change: Change, op: PdfOp & { kind: 'insertPages' }): void {
  checkPages(change.view);
  const from = openOther(op.data, 'The other PDF');
  const all = from.pages();
  const pages = (op.take ?? all.map((_, i) => i)).map((i) => all[i] ?? invalid('The other PDF does not have this page.'));
  if (!pages.length) return;
  if (new Set(pages).size !== pages.length) invalid();
  const sink: Sink = { reserve: () => change.add(null), fill: (ref, value) => change.set(ref.num, value) };
  placeCopies(change, from, copyPages(from, pages, sink), sink, op.before);
}

function placeCopies(change: Change, from: View, copied: Copied, sink: Sink, target: string | null): void {
  // Two fields with one name would be the same field: the new ones get a number.
  const form = change.view.dict(change.view.root().dict.raw('AcroForm'));
  const names = new Set(change.view.list(form?.raw('Fields')).map((ref) => decodeText(change.view.at(change.view.dict(ref), 'T'))));
  for (const field of copied.fields) {
    let free = field.name;
    for (let i = 2; names.has(free); i++) free = `${field.name}_${i}`;
    names.add(free);
    const set: Record<string, Obj | undefined> = free === field.name ? {} : { T: encodeText(free) };
    // Values the field took from its own form.
    const other = from.dict(from.root().dict.raw('AcroForm'));
    for (const key of ['DA', 'Q']) if (!field.dict.has(key) && other?.has(key)) set[key] = from.at(other, key);
    if (Object.keys(set).length) change.edit(field.ref.num, set);
  }
  const copyValue = (value: Obj): Obj => copyLoose(from, value, sink);
  const root = change.view.root();
  const set = catalogWith(change.view, root.dict, from, copied, copyValue);
  if (Object.keys(set).length) change.edit(root.num, set);
  const before = target === null ? null : pageOf(change.view, target);
  keepLabels(change, () => putIn(change, copied.pages.map((ref) => ({ num: ref.num, parent: -1, inherited: {} })), before));
  for (const ref of copied.pages) change.touched.add(ref.num);
}

/** The longest side of a page that gets the size of its picture: a photo has more pixels than any page has points. */
const MAX_PICTURE_PAGE = 1191; // A3

/** A page with one picture on it, as large as fits and in the middle. */
function picturePage(change: Change, data: Uint8Array, size: [number, number] | null, margin: number): Ref {
  const picture = addPicture(change, data);
  const [w, h] = picture.turn > 4 ? [picture.height, picture.width] : [picture.width, picture.height];
  let k = Math.min(0.75, (MAX_PICTURE_PAGE - margin * 2) / Math.max(w, h));
  let page = [w, h].map((v) => Math.max(3, v * k) + margin * 2);
  if (size) {
    // The paper is turned for a wide picture. A small picture is not blown up more than twice.
    page = w > h === size[0] > size[1] || w === h ? size : [size[1], size[0]];
    k = Math.min((page[0] - margin * 2) / w, (page[1] - margin * 2) / h, 1.5);
  }
  const [width, height] = [w * k, h * k];
  const content = `q ${num(width)} 0 0 ${num(height)} ${num((page[0] - width) / 2)} ${num((page[1] - height) / 2)} cm ${EXIF_MATRIX[picture.turn]} cm /Im0 Do Q`;
  return change.add(dict({ Type: name('Page'), MediaBox: [0, 0, ...roundAll(page)], Resources: dict({ XObject: dict({ Im0: picture.ref }) }), Contents: change.add(makeStream({}, content)) }));
}

function insertFiles(change: Change, op: PdfOp & { kind: 'insertFiles' }): void {
  checkPages(change.view);
  const before = op.before === null ? null : pageOf(change.view, op.before);
  const marks: Mark[] = [];
  for (const file of op.files) {
    let first: Ref;
    let kids: Mark[] = [];
    if (file.type === 'picture') {
      try {
        first = picturePage(change, file.data, op.size, op.margin);
      } catch (err) {
        if (err instanceof EngineRefusal) return invalid(`“${file.name}”: ${err.message}`);
        throw err;
      }
      const page = { num: first.num, parent: -1, inherited: {} };
      keepLabels(change, () => putIn(change, [page], before && pageOf(change.view, op.before!)));
      change.touched.add(first.num);
    } else {
      const from = openOther(file.data, `“${file.name}”`);
      const sink: Sink = { reserve: () => change.add(null), fill: (ref, value) => change.set(ref.num, value) };
      const pages = from.pages();
      const copied = copyPages(from, pages, sink);
      placeCopies(change, from, copied, sink, op.before);
      [first] = copied.pages;
      if (op.bookmarks) kids = copyMarks(change, from, new Map(pages.map((page, i) => [page.num, copied.pages[i]])));
    }
    if (!op.bookmarks) continue;
    const title = file.name.replace(/\.[^.]*$/, '').trim() || file.name;
    marks.push(newMark(change, { Title: encodeText(title), Dest: [first, name('Fit')] }, kids));
  }
  if (!marks.length) return;
  // In front of the first bookmark of a page after the new ones.
  const order = new Map(change.view.pages().map((page, i) => [change.view.id(page.num), i]));
  const next = before && order.get(op.before!)!;
  const infos = next === null ? [] : readBookmarks(change.view).filter((mark) => mark.level === 0);
  const at = infos.findIndex((mark) => mark.to !== undefined && order.get(mark.to)! >= next!);
  editMarks(change, (top) => void top.splice(at < 0 ? top.length : at, 0, ...marks));
}

function duplicatePages(change: Change, ids: string[]): void {
  const { view } = change;
  checkPages(view);
  const wanted = new Set(pagesOf(view, ids).map((page) => page.num));
  const all = view.pages();
  const pages = all.filter((page) => wanted.has(page.num));
  const next = all[all.indexOf(pages[pages.length - 1]) + 1];
  const sink: Sink = { reserve: () => change.add(null), fill: (ref, value) => change.set(ref.num, value) };
  placeCopies(change, view, copyPages(view, pages, sink, undefined, true), sink, next ? view.id(next.num) : null);
}

/** The size of one unit of the page in points (/UserUnit; 1 on almost all pages). */
function userUnit(view: View, page: PageNode): number {
  const unit = view.at(view.dict(view.object(page.num)), 'UserUnit');
  return typeof unit === 'number' && unit > 0 ? unit : 1;
}

function addPage(change: Change, like: string, before: string | null): void {
  const { view } = change;
  checkPages(view);
  const model = pageOf(view, like);
  const unit = userUnit(view, model);
  const page = change.add(dict({ Type: name('Page'), MediaBox: [0, 0, ...roundAll(upright(view.pageBox(model), view.pageRotate(model)))], Resources: dict({}), UserUnit: unit === 1 ? undefined : unit }));
  keepLabels(change, () => putIn(change, [{ num: page.num, parent: -1, inherited: {} }], before === null ? null : pageOf(change.view, before)));
  change.touched.add(page.num);
}

// ----- crop -----

/** Smaller than this nothing on a page can be read or clicked. */
const MIN_PAGE = 20;

/** Only the crop box changes: what lies outside is hidden, not removed. */
function cropPages(change: Change, ids: string[], [left, top, right, bottom]: number[]): void {
  checkPages(change.view);
  if (!left && !top && !right && !bottom) return;
  const { view } = change;
  const order = view.pages();
  for (const page of pagesOf(view, ids)) {
    const angle = view.pageRotate(page);
    const [x1, y1, x2, y2] = view.pageBox(page);
    // The sides of the reader as those of the PDF: left, bottom, right, top.
    const cut = angle === 90 ? [top, left, bottom, right] : angle === 180 ? [right, top, left, bottom] : angle === 270 ? [bottom, right, top, left] : [left, bottom, right, top];
    const unit = userUnit(view, page);
    const box = [x1 + cut[0] / unit, y1 + cut[1] / unit, x2 - cut[2] / unit, y2 - cut[3] / unit];
    if (box[2] - box[0] < MIN_PAGE || box[3] - box[1] < MIN_PAGE) blocked(`Page ${order.findIndex((p) => p.num === page.num) + 1} would be too small. Choose smaller margins or other pages.`);
    change.edit(page.num, { CropBox: roundAll(box) });
    change.touched.add(page.num);
  }
  change.pagesChanged = true;
}

function uncropPages(change: Change, ids: string[]): void {
  const { view } = change;
  checkPages(view);
  for (const page of pagesOf(view, ids)) {
    if (!isCropped(view, page)) continue;
    // (a crop box from the page tree would come back)
    change.edit(page.num, { CropBox: page.inherited.CropBox === undefined ? undefined : view.pageValue(page, 'MediaBox') });
    change.touched.add(page.num);
    change.pagesChanged = true;
  }
}

// ----- page numbers, watermark, header and footer -----
// They are drawn over the content of a page by streams of their own: [Start, the old content, End, Watermark, ..., Numbers]. Start and
// End save the graphics state and bring it back, whatever the old content leaves behind. The streams and the drawings have a
// key of FileStudio, so they are found again, also in a later session, and taken out without touching the rest.

const PART = 'FileStudioPart';
/** The names of the drawings in the resources of the page, and of the streams that place them. */
const MARK_NAMES: Record<PdfPageMark, string> = { watermark: 'FileStudioWatermark', header: 'FileStudioHeader', footer: 'FileStudioFooter', numbers: 'FileStudioNumbers' };

/** The text of a mark on a page (undefined: it has none). */
function markText(view: View, page: PageNode, mark: PdfPageMark): string | undefined {
  const look = view.dict(view.dict(view.dict(view.pageValue(page, 'Resources'))?.raw('XObject'))?.raw(MARK_NAMES[mark]));
  return look?.has(PART) ? decodeText(view.at(look, PART)) : undefined;
}

/** The drawing states (q) and marked parts (BDC) a content leaves open; null when it closes more than it opened. */
function openStates(data: Buffer): { states: number; parts: number } | null {
  let [states, parts, at] = [0, 0, 0];
  while (at < data.length) {
    const c = data[at];
    if (c === 40) {
      // A string: brackets inside of it count, those after a backslash do not.
      for (let level = 0; at < data.length; at++) {
        if (data[at] === 92) at++;
        else if (data[at] === 40) level++;
        else if (data[at] === 41 && --level === 0) break;
      }
      at++;
    } else if (c === 37) while (at < data.length && data[at] !== 10 && data[at] !== 13) at++;
    else if (c === 60 && data[at + 1] === 60) at += 2;
    else if (c === 60) while (at < data.length && data[at++] !== 62);
    else if (isSpace(c) || (isDelimiter(c) && c !== 47)) at++;
    else {
      const from = at++;
      while (at < data.length && !isSpace(data[at]) && !isDelimiter(data[at])) at++;
      if (at - from > 3 || c === 47) continue;
      const word = data.toString('latin1', from, at);
      if (word === 'q') states++;
      else if (word === 'Q' && --states < 0) return null;
      else if (word === 'BDC' || word === 'BMC') parts++;
      else if (word === 'EMC') parts = Math.max(0, parts - 1);
      else if (word === 'ID') {
        // The bytes of a picture: up to an EI with plain text (or nothing) after it.
        for (;;) {
          at = data.indexOf('EI', at + 1);
          if (at < 0) return null;
          if (isSpace(data[at - 1]) && (at + 2 >= data.length || isSpace(data[at + 2])) && data.subarray(at + 2, at + 12).every((b) => isSpace(b) || (b > 31 && b < 127))) break;
        }
        at += 2;
      }
    }
  }
  return { states, parts };
}

interface MarkDrawing {
  /** The drawing for the resources. */
  look: Ref;
  /** What places it: the content of the stream. */
  content: string;
}

/** What stands over the old content of a page: the streams in their order, and what changes in the drawings of its resources. */
interface OverPage {
  placed: Obj[];
  drawings: Record<string, Obj | undefined>;
}

/** Writes new streams over the content of the pages. `of`: the streams of FileStudio a page has already, by their key. */
function overPages(change: Change, wanted: (page: PageNode) => boolean, make: (page: PageNode, of: (part: string) => Obj[], stream: (part: string, content: string) => Ref) => OverPage): void {
  const { view } = change;
  checkPages(view);
  const partOf = (item: Obj): string | undefined => {
    const part = view.at(view.dict(item), PART);
    return part instanceof Name ? part.name : undefined;
  };
  const ends = new Map<string, string>(); // content -> what closes it (pages can share their content)
  let room = MAX_UNPACKED;
  // First everything is read, then written: a page that cannot be read refuses all of it.
  const plan = view.pages().flatMap((page, i) => {
    if (!wanted(page)) return [];
    const raw = view.dict(view.object(page.num))?.raw('Contents');
    const all = view.value(raw) instanceof Stream ? [raw!] : view.list(raw).filter((item) => view.value(item) instanceof Stream);
    const base = all.filter((item) => partOf(item) === undefined);
    const key = source(base);
    if (base.length && !ends.has(key)) {
      const pieces: Buffer[] = [];
      let open: ReturnType<typeof openStates> = null;
      try {
        for (const item of base) {
          const piece = unpack(view.value(item) as Stream, (v) => view.value(v), Math.max(1, room));
          if (!piece) break;
          room -= piece.length;
          pieces.push(piece, latin1('\n'));
        }
        if (pieces.length === base.length * 2) open = openStates(Buffer.concat(pieces));
      } catch (err) {
        if (!(err instanceof Damaged)) throw err;
      }
      if (!open) return blocked(`FileStudio cannot read the content of page ${i + 1} safely, so it puts nothing over it. Choose other pages.`);
      ends.set(key, `\n${'EMC '.repeat(open.parts)}${'Q '.repeat(open.states + 1)}`);
    }
    return [{ page, base, end: ends.get(key), others: all.filter((item) => partOf(item) !== undefined) }];
  });
  const streams = new Map<string, Ref>();
  const stream = (part: string, content: string): Ref => {
    const key = `${part} ${content}`;
    if (!streams.has(key)) streams.set(key, change.add(makeStream({ [PART]: name(part) }, content)));
    return streams.get(key)!;
  };
  for (const { page, base, end, others } of plan) {
    const { placed, drawings: made } = make(page, (part) => others.filter((item) => partOf(item) === part), stream);
    const contents: Obj[] = placed.length && base.length ? [stream('Start', 'q\n'), ...base, stream('End', end!), ...placed] : [...base, ...placed];
    const resources = view.dict(view.pageValue(page, 'Resources')) ?? dict({});
    const drawings = (view.dict(resources.raw('XObject')) ?? dict({})).with(made);
    change.edit(page.num, { Contents: contents.length > 1 ? contents : contents[0], Resources: resources.with({ XObject: drawings.map.size ? drawings : undefined }) });
    change.touched.add(page.num);
    change.pagesChanged = true;
  }
}

/** Puts a mark on the pages that `draw` gives a drawing for; the other pages lose theirs. */
function setMarks(change: Change, mark: PdfPageMark, chosen: ReadonlySet<number>, draw: (page: PageNode, index: number) => MarkDrawing): void {
  const { view } = change;
  let index = 0;
  overPages(change, (page) => chosen.has(page.num) || markText(view, page, mark) !== undefined, (page, of, stream) => {
    const made = chosen.has(page.num) ? draw(page, index++) : null;
    const placed = PAGE_MARKS.flatMap((kind): Obj[] => (kind !== mark ? of(MARK_NAMES[kind]) : made ? [stream(MARK_NAMES[mark], made.content)] : []));
    return { placed: [...placed, ...of(FLAT)], drawings: { [MARK_NAMES[mark]]: made?.look } };
  });
}

/** Points of the page as the reader sees it (from its bottom left corner) -> points of the PDF. */
function pageMatrix(view: View, page: PageNode): string {
  const [x1, y1, x2, y2] = view.pageBox(page);
  const angle = view.pageRotate(page);
  return [...rotation(angle).slice(0, 4), angle === 90 || angle === 180 ? x2 : x1, angle === 180 || angle === 270 ? y2 : y1].map(num).join(' ');
}
const placing = (kind: string, view: View, page: PageNode, matrix: number[], mark: PdfPageMark): string =>
  `/Artifact << /Type /Pagination /Subtype /${kind} >> BDC q ${pageMatrix(view, page)} cm ${matrix.map(num).join(' ')} cm /${MARK_NAMES[mark]} Do Q EMC`;
const markLook = (look: Stream, text: string): Stream => new Stream(look.dict.with({ [PART]: encodeText(text) }), look.data);

function addNumbers(change: Change, op: PdfOp & { kind: 'addNumbers' }): void {
  const { view } = change;
  const chosen = new Set(pagesOf(view, op.pages).map((page) => page.num));
  const last = op.start + chosen.size - 1;
  const font = standardFont('Helv');
  const { size } = op;
  const [side, across] = op.place.split('-');
  setMarks(change, 'numbers', chosen, (page, index) => {
    const text = op.format.replace('9', String(last)).replace('1', String(op.start + index));
    const wide = textWidth(font, text, size);
    const look = drawing(`BT ${rgb(op.color, 'rg')} /Helv ${num(size)} Tf 0 0 Td ${stringSource(text)} Tj ET`, [0, -size * 0.25, wide, size], { Font: dict({ Helv: font.font }) });
    const [width, height] = upright(view.pageBox(page), view.pageRotate(page));
    const k = Math.min(1 / userUnit(view, page), (width * 0.9) / wide, (height * 0.2) / size);
    const margin = Math.min(28 / userUnit(view, page), width / 20, height / 20);
    const x = across === 'left' ? margin : across === 'right' ? width - margin - wide * k : (width - wide * k) / 2;
    const y = side === 'top' ? height - margin - size * 0.72 * k : margin;
    return { look: change.add(markLook(look, text)), content: placing(side === 'top' ? 'Header' : 'Footer', view, page, [k, 0, 0, k, x, y], 'numbers') };
  });
}

function addHeader(change: Change, op: PdfOp & { kind: 'addHeader' }): void {
  const { view } = change;
  const all = view.pages().map((page) => page.num);
  const chosen = new Set(pagesOf(view, op.pages).map((page) => page.num));
  const font = standardFont('Helv');
  const { size } = op;
  const pictures = op.texts.map((_, i) => op.pictures?.[i] ?? null);
  const images = pictures.map((picture) => (picture ? addPicture(change, picture.data).ref : undefined));
  const looks = new Map<string, Ref>();
  setMarks(change, op.where, chosen, (page) => {
    const [width, height] = upright(view.pageBox(page), view.pageRotate(page));
    const unit = 1 / userUnit(view, page);
    const k = Math.min(unit, (height * 0.2) / size);
    const margin = Math.min(28 * unit, width / 20, height / 20);
    const line = (width - margin * 2) / k;
    const texts = op.texts.map((text, i) => (pictures[i] ? '' : text.replaceAll('{pages}', String(all.length)).replaceAll('{page}', String(all.indexOf(page.num) + 1))));
    const key = JSON.stringify([texts, num(line)]);
    let look = looks.get(key);
    if (!look) {
      const bytes = texts.map((text) => encodeWith(font, text) ?? invalid(NEEDS_PICTURE));
      const [left, middle, right] = bytes.map((text, i) => pictures[i]?.width ?? textWidth(font, text, size));
      // Smaller letters when the three texts would run into each other.
      const need = middle ? middle + 2 * (Math.max(left, right) + (left || right ? size : 0)) : left + right + (left && right ? size : 0);
      const fit = Math.min(1, line / need);
      const parts = bytes.map((text, i) => {
        const x = [0, (line - middle * fit) / 2, line - right * fit][i];
        const picture = pictures[i];
        if (picture) return `q ${num(picture.width * fit)} 0 0 ${num(picture.height * fit)} ${num(x)} ${num(-size * 0.25 * fit)} cm /Im${i} Do Q`;
        return text ? `BT ${rgb(op.color, 'rg')} /Helv ${num(size * fit)} Tf ${num(x)} 0 Td ${stringSource(text)} Tj ET` : '';
      });
      const top = Math.max(size, ...pictures.map((picture) => picture?.height ?? 0));
      looks.set(key, (look = change.add(markLook(drawing(parts.filter(Boolean).join('\n'), [0, -size * 0.25, line, top], {
        Font: dict({ Helv: font.font }), ...(op.pictures ? { XObject: dict(Object.fromEntries(images.map((image, i) => [`Im${i}`, image]))) } : {}),
      }), op.texts.join('\t')))));
    }
    const y = op.where === 'header' ? height - margin - size * 0.72 * k : margin;
    return { look, content: placing(op.where === 'header' ? 'Header' : 'Footer', view, page, [k, 0, 0, k, margin, y], op.where) };
  });
}

function addWatermark(change: Change, op: PdfOp & { kind: 'addWatermark' }): void {
  const { view } = change;
  const chosen = new Set(pagesOf(view, op.pages).map((page) => page.num));
  const font = standardFont('HeBo');
  const bytes = op.picture ? '' : (encodeWith(font, op.text) ?? invalid(NEEDS_PICTURE));
  // Drawn 100 points high, then fitted to each page.
  const [wide, high] = op.picture ? [op.picture.width, op.picture.height] : [textWidth(font, bytes, 100), 100];
  let look: Ref | undefined;
  setMarks(change, 'watermark', chosen, (page) => {
    look ??= change.add(markLook(drawing(
      op.picture ? `/GS0 gs ${num(wide)} 0 0 ${num(high)} 0 0 cm /Im0 Do` : `/GS0 gs BT ${rgb(op.color, 'rg')} /HeBo 100 Tf 0 14 Td ${stringSource(bytes)} Tj ET`,
      [0, op.picture ? 0 : -10, wide, high],
      { ExtGState: graphicsState(op.opacity, false), ...(op.picture ? { XObject: dict({ Im0: addPicture(change, op.picture.data).ref }) } : { Font: dict({ HeBo: font.font }) }) },
    ), op.text));
    const [width, height] = upright(view.pageBox(page), view.pageRotate(page));
    const [cos, sin] = op.diagonal ? [Math.SQRT1_2, Math.SQRT1_2] : [1, 0];
    const k = op.scale * Math.min((width * 0.95) / (wide * cos + high * sin), (height * 0.95) / (wide * sin + high * cos));
    const [a, b] = [cos * k, sin * k];
    return { look, content: placing('Watermark', view, page, [a, b, -b, a, (width - wide * a + high * b) / 2, (height - wide * b - high * a) / 2], 'watermark') };
  });
}

// ----- flatten -----

const FLAT = 'FileStudioFlat';

/** The drawing an annotation shows now (its number), or null when it shows none. */
function lookOf(view: View, a: Dict): Ref | null {
  let look = view.dict(a.raw('AP'))?.raw('N');
  if (!(view.value(look) instanceof Stream)) {
    const state = view.at(a, 'AS');
    look = state instanceof Name ? view.dict(look)?.raw(state.name) : undefined;
  }
  return look instanceof Ref && view.value(look) instanceof Stream ? look : null;
}

/** Where a drawing stands on the page: its box, turned by its own matrix, fills the box of the annotation (PDF 32000, 12.5.5). */
function lookPlace(view: View, look: Dict, rect: PdfRect): number[] {
  const box = view.rect(look.raw('BBox')) ?? [0, 0, 0, 0];
  const m = view.numbers(look.raw('Matrix')) ?? [1, 0, 0, 1, 0, 0];
  const corners = [[box[0], box[1]], [box[2], box[1]], [box[2], box[3]], [box[0], box[3]]].map(([x, y]) => [m[0] * x + m[2] * y + m[4], m[1] * x + m[3] * y + m[5]]);
  const [xs, ys] = [corners.map(([x]) => x), corners.map(([, y]) => y)];
  const [x1, y1, x2, y2] = [Math.min(...xs), Math.min(...ys), Math.max(...xs), Math.max(...ys)];
  if (x1 === x2 || y1 === y2) return [1, 0, 0, 1, rect[0], rect[1]]; // (as pdf.js)
  const [w, h] = [(rect[2] - rect[0]) / (x2 - x1), (rect[3] - rect[1]) / (y2 - y1)];
  return [w, 0, 0, h, rect[0] - x1 * w, rect[1] - y1 * h];
}

function hasValue(view: View, field: number): boolean {
  const value = fieldValue(view, field, 'V');
  return !(value === null || isName(value, 'Off') || (value instanceof Str && !decodeText(value)) || (Array.isArray(value) && !value.length));
}

/** The drawings of comments and fields are placed by the page itself; the comments and fields go. Refused when a page would look different. */
function flatten(change: Change, op: PdfOp & { kind: 'flatten' }): void {
  const { view } = change;
  checkPages(view);
  const root = view.root();
  const form = view.dict(root.dict.raw('AcroForm'));
  if (op.fields && view.at(form, 'NeedAppearances') === true) return blocked('This form asks every program to draw its fields itself, so the file has no sure picture of them. FileStudio cannot flatten it.');
  const plan = new Map<number, { look: Ref; at: number[] }[]>();
  const comments: string[] = [];
  view.pages().forEach((page, i) => {
    const list: { look: Ref; at: number[] }[] = [];
    const left: PdfRect[] = [];
    for (const item of view.list(view.dict(view.object(page.num))?.raw('Annots'))) {
      const a = view.dict(item);
      const rect = view.rect(a?.raw('Rect'));
      if (!a || !rect) continue;
      const field = isName(view.at(a, 'Subtype'), 'Widget');
      const flags = view.number(a.raw('F'), 0);
      if (flags & 34) { // (hidden, as in isHidden)
        // Not on the screen, but on paper: nobody would see that it goes.
        const node = item instanceof Ref ? fieldOf(view, item.num) : null;
        if (field && op.fields && (flags & 6) === 4 && (lookOf(view, a) || (node ? hasValue(view, node.num) : view.at(a, 'V') !== null))) return blocked(`The field “${node ? fieldName(view, node.num) : decodeText(view.at(a, 'T'))}” on page ${i + 1} shows only in print, so it would be lost. FileStudio cannot flatten this form.`);
        continue;
      }
      if (!(item instanceof Ref)) {
        if (field && op.fields) return blocked(`Page ${i + 1} has a form field in a form FileStudio does not know. It cannot flatten it.`);
        if (lookOf(view, a) || !['Link', 'Popup'].some((kind) => isName(view.at(a, 'Subtype'), kind))) left.push(rect);
        continue;
      }
      const id = item.num;
      const info = field ? null : readAnnot(view, id);
      const goes = field ? op.fields : op.comments && !!info?.own && !info.replyTo && info.type !== 'note' && info.type !== 'link';
      const look = lookOf(view, a);
      if (!goes) {
        if (look || (info && info.type !== 'link')) left.push(rect); // (a reader draws a comment without a picture itself)
        continue;
      }
      if (info) comments.push(info.id);
      if (!look) {
        if (!field) return blocked(`A comment on page ${i + 1} has no picture in the file, so it would be lost. Change its colour or its size, then flatten.`);
        if (isName(view.at(a, 'AS'), 'Off') && view.at(view.dict(a.raw('AP')), 'N') instanceof Dict) continue; // (a box that is off often has no picture)
        const node = fieldOf(view, id);
        if (node && hasValue(view, node.num)) return blocked(`The field “${fieldName(view, node.num)}” on page ${i + 1} has a value, but the file has no picture of it. Fill the field in again, then flatten.`);
        continue;
      }
      if (field && !(flags & 4)) {
        const node = fieldOf(view, id);
        return blocked(`The field “${node ? fieldName(view, node.num) : ''}” on page ${i + 1} shows only on the screen. Flattened, it would be printed too. FileStudio cannot flatten this form.`);
      }
      if (a.has('OC')) return blocked(`Page ${i + 1} has a field or comment on a layer that can be switched off. FileStudio cannot flatten it.`);
      if (left.some((box) => box[0] < rect[2] && rect[0] < box[2] && box[1] < rect[3] && rect[1] < box[3])) return blocked(`On page ${i + 1} something to flatten lies over a comment or field that stays. It would go behind it, so nothing was flattened.`);
      const stream = view.dict(look)!;
      // (some programs leave out what a drawing on the page needs)
      if (!isName(view.at(stream, 'Subtype'), 'Form') || !stream.has('Resources')) change.edit(look.num, { Subtype: name('Form'), ...(stream.has('Resources') ? {} : { Resources: dict({}) }) });
      list.push({ look, at: lookPlace(view, stream, rect) });
    }
    if (list.length) plan.set(page.num, list);
  });
  if (!comments.length && !(op.fields && form)) return invalid('There is nothing to flatten in this PDF.');
  overPages(change, (page) => plan.has(page.num), (page, of, stream) => {
    const known = view.dict(view.dict(view.pageValue(page, 'Resources'))?.raw('XObject'));
    const drawings: Record<string, Obj> = {};
    let next = 1;
    const content = plan.get(page.num)!.map(({ look, at }) => {
      while (known?.has(FLAT + next)) next++;
      drawings[FLAT + next] = look;
      return `q ${at.map(num).join(' ')} cm /${FLAT}${next++} Do Q`;
    });
    return { placed: [...PAGE_MARKS.flatMap((mark) => of(MARK_NAMES[mark])), ...of(FLAT), stream(FLAT, content.join('\n'))], drawings };
  });
  if (comments.length) deleteAnnots(change, comments);
  if (!op.fields) return;
  for (const page of change.view.pages()) {
    const list = change.view.list(view.dict(change.view.object(page.num))?.raw('Annots'));
    const kept = list.filter((item) => !isName(view.at(view.dict(item), 'Subtype'), 'Widget'));
    if (kept.length < list.length) setAnnots(change, page.num, kept);
  }
  change.edit(root.num, { AcroForm: undefined });
}

/** Copies one value (a font) with all it uses. */
function copyLoose(from: View, value: Obj, sink: Sink): Obj {
  const map = new Map<number, Ref>();
  const copy = (v: Obj, depth: number): Obj => {
    if (depth > MAX_DEPTH) throw new Damaged('nested too deeply');
    if (v instanceof Ref) {
      let ref = map.get(v.num);
      if (!ref) {
        map.set(v.num, (ref = sink.reserve()));
        const target = from.object(v.num);
        sink.fill(ref, target instanceof Stream ? new Stream(copy(target.dict, depth + 1) as Dict, target.data) : copy(target, depth + 1));
      }
      return ref;
    }
    if (Array.isArray(v)) return v.map((item) => copy(item, depth + 1));
    if (v instanceof Dict) return dict(Object.fromEntries([...v.map].map(([key, item]) => [key, copy(item, depth + 1)])));
    return v;
  };
  return copy(value, 0);
}

/** A new PDF with only these pages, their bookmarks and their labels: nothing of the other pages is in it. */
function extractPages(view: View, ids: string[]): Uint8Array {
  checkPages(view);
  const wanted = new Set(pagesOf(view, ids).map((page) => page.num));
  const pages = view.pages().filter((page) => wanted.has(page.num));
  if (!pages.length) invalid();
  const objects: Obj[] = [null, null]; // 1 = catalog, 2 = page tree
  const sink: Sink = {
    reserve: () => refOf(objects.push(null)),
    fill: (ref, value) => {
      objects[ref.num - 1] = value;
    },
  };
  const copied = copyPages(view, pages, sink);
  for (const ref of copied.pages) objects[ref.num - 1] = (objects[ref.num - 1] as Dict).with({ Parent: refOf(2) });
  const old = view.root().dict;
  const keep: Record<string, Obj | undefined> = {};
  // (only simple values: nothing that leads to other objects)
  const simple = (value: Obj): Obj => (value instanceof Name || value instanceof Str || typeof value !== 'object' ? value : Array.isArray(value) ? value.filter((item) => item instanceof Name || typeof item === 'number') : null);
  for (const key of ['Lang', 'PageLayout']) if (old.has(key)) keep[key] = simple(view.at(old, key));
  const settings = view.dict(old.raw('ViewerPreferences'));
  if (settings) keep.ViewerPreferences = dict(Object.fromEntries([...settings.map].map(([key, value]) => [key, simple(view.value(value))])));
  objects[1] = dict({ Type: name('Pages'), Kids: copied.pages, Count: pages.length });
  const form = view.dict(old.raw('AcroForm'));
  const more = catalogWith(null, dict({}), view, copied, (value) => copyLoose(view, value, sink));
  for (const key of ['DA', 'Q']) if (more.AcroForm instanceof Dict && form?.has(key)) more.AcroForm = more.AcroForm.with({ [key]: view.at(form, key) });
  const size = objects.length;
  const marks = copyMarks({ add: (value) => refOf(objects.push(value)) }, view, new Map(pages.map((page, i) => [page.num, copied.pages[i]])), true);
  if (marks.length) {
    const list = refOf(objects.push(dict({ Type: name('Outlines') })));
    for (const [id, links] of markLinks(view, marks, list.num, refOf)) objects[id - 1] = (objects[id - 1] as Dict).with(links);
    more.Outlines = list;
  } else objects.length = size; // (errors in them: nothing stays of those before)
  const labels = readLabels(view);
  if (labels) more.PageLabels = labelTree(pages.map((page) => labels.get(page.num)!));
  objects[0] = dict({ Type: name('Catalog'), Pages: refOf(2), ...keep, ...more });
  const title = propertyModel(view).propertiesLocked ? null : view.at(view.dict(view.info()), 'Title');
  const head = latin1('%PDF-1.7\n%\xe2\xe3\xcf\xd3\n');
  if (title instanceof Str) objects.push(dict({ Title: title }));
  const body = writeObjects(
    objects.map((value, i) => [i + 1, 0, objectBytes(value, undefined, false)]),
    head.length,
    { Root: refOf(1), ...(title instanceof Str ? { Info: refOf(objects.length) } : {}) },
    false,
    objects.length + 1,
  );
  return plainBytes(Buffer.concat([head, body]));
}

// ===== OPS: BOOKMARKS =====

const MAX_MARKS = 50_000;
const BAD_MARKS = 'The bookmarks of this PDF have errors. FileStudio does not change them.';

/** A bookmark in the tree of the file. */
interface Mark {
  num: number;
  dict: Dict;
  kids: Mark[];
}

/** The tree of bookmarks. Throws Damaged when its links do not fit together. */
function readMarks(view: View): Mark[] {
  const seen = new Set<number>();
  const level = (parent: Dict | null, depth: number): Mark[] => {
    const out: Mark[] = [];
    for (let at = parent?.raw('First'); at !== undefined && view.value(at) !== null; ) {
      const node = view.dict(at);
      if (!(at instanceof Ref) || !node || seen.has(at.num) || seen.size >= MAX_MARKS || depth > MAX_DEPTH) throw new Damaged('wrong bookmarks');
      seen.add(at.num);
      out.push({ num: at.num, dict: node, kids: level(node, depth + 1) });
      at = node.raw('Next');
    }
    return out;
  };
  return level(view.dict(view.root().dict.raw('Outlines')), 0);
}

const isClosed = (view: View, mark: Pick<Mark, 'dict'>): boolean => view.number(mark.dict.raw('Count'), 0) < 0;

/** Finds explicit destinations; the names of the file are read once, for all bookmarks. */
function destinations(view: View): (value: Obj) => Obj[] | null {
  if (view.places) return view.places;
  let names: Map<string, Obj> | undefined;
  return (view.places = (value) => {
    let found = view.value(value);
    if (found instanceof Str) {
      if (!names) {
        const all = (names = new Map<string, Obj>());
        const seen = new Set<Dict>();
        const walk = (node: Dict | null, depth: number): void => {
          if (!node || depth > MAX_DEPTH || seen.has(node)) return;
          seen.add(node);
          const list = view.list(node.raw('Names'));
          for (let i = 0; i + 1 < list.length; i += 2) {
            const key = view.value(list[i]);
            if (key instanceof Str && !all.has(key.bytes)) all.set(key.bytes, list[i + 1]);
          }
          for (const kid of view.list(node.raw('Kids'))) walk(view.dict(kid), depth + 1);
        };
        walk(view.dict(view.dict(view.root().dict.raw('Names'))?.raw('Dests')), 0);
      }
      found = view.value(names.get(found.bytes));
    } else if (found instanceof Name) found = view.at(view.dict(view.root().dict.raw('Dests')), found.name);
    if (found instanceof Dict) found = view.at(found, 'D');
    return Array.isArray(found) ? found : null;
  });
}

/** The page a destination names; some programs write its place in the file instead (from 0). */
const pageNumber = (view: View, page: Obj | undefined): number | undefined => (page instanceof Ref ? page.num : typeof page === 'number' ? view.pages()[page]?.num : undefined);

/** Where a bookmark goes: the page (object number) and the place on it, or an address. */
function markTarget(view: View, mark: Dict, find: (value: Obj) => Obj[] | null): { page?: number; place?: Obj[]; href?: string } {
  const action = view.dict(mark.raw('A'));
  const raw = mark.raw('Dest') ?? (isName(view.at(action, 'S'), 'GoTo') ? action!.raw('D') : undefined);
  if (raw === undefined) {
    const uri = isName(view.at(action, 'S'), 'URI') ? view.at(action, 'URI') : null;
    return uri instanceof Str ? { href: uri.bytes } : {};
  }
  const [page, ...place] = find(raw) ?? [];
  const target = pageNumber(view, page);
  return target === undefined ? {} : { page: target, place: place.slice(0, 5).map((v) => view.value(v)) };
}

function readBookmarks(view: View): PdfBookmark[] {
  const out: PdfBookmark[] = [];
  const known = new Set(view.pages().map((page) => page.num));
  const find = destinations(view);
  const walk = (marks: Mark[], level: number): void => {
    for (const mark of marks) {
      const { page, place, href } = markTarget(view, mark.dict, find);
      const flags = view.number(mark.dict.raw('F'), 0);
      out.push({
        id: view.id(mark.num), title: decodeText(view.at(mark.dict, 'Title')).replace(/[\0\r\n]+/g, ' '), level,
        ...(page !== undefined && known.has(page) ? { to: view.id(page), view: place!.map((v) => (v instanceof Name ? v.name : typeof v === 'number' ? v : null)) } : {}),
        ...(href === undefined ? {} : { href }),
        ...(mark.kids.length && isClosed(view, mark) ? { closed: true as const } : {}), ...(flags & 2 ? { bold: true as const } : {}), ...(flags & 1 ? { italic: true as const } : {}),
      });
      walk(mark.kids, level + 1);
    }
  };
  walk(readMarks(view), 0);
  return out;
}

/** The bookmarks for the page; those of a file with errors in them are only shown by pdf.js. */
function bookmarkModel(view: View): Pick<PdfEditModel, 'bookmarks' | 'bookmarksLocked'> {
  try {
    return { bookmarks: readBookmarks(view) };
  } catch (err) {
    if (!(err instanceof Damaged)) throw err;
    return { bookmarks: [], bookmarksLocked: BAD_MARKS };
  }
}

/** What ties every bookmark (and the root) to the others. */
function markLinks(view: View, top: Mark[], root: number, refTo = (num_: number): Ref => view.ref(num_)): Map<number, Record<string, Obj | undefined>> {
  const out = new Map<number, Record<string, Obj | undefined>>();
  const ref = (mark: Mark | undefined): Obj | undefined => mark && refTo(mark.num);
  /** The number of bookmarks that show when the one above is open. */
  const walk = (marks: Mark[], parent: number): number =>
    marks.reduce((sum, mark, i) => {
      const below = walk(mark.kids, mark.num);
      const closed = isClosed(view, mark);
      out.set(mark.num, { Parent: refTo(parent), Prev: ref(marks[i - 1]), Next: ref(marks[i + 1]), First: ref(mark.kids[0]), Last: ref(mark.kids.at(-1)), Count: mark.kids.length ? (closed ? -below : below) : undefined });
      return sum + 1 + (closed ? 0 : below);
    }, 0);
  const count = walk(top, root);
  out.set(root, { First: ref(top[0]), Last: ref(top.at(-1)), Count: count || undefined });
  return out;
}

/** Changes the tree with `work`, then writes only the bookmarks whose links are other ones now. */
function editMarks(change: Change, work: (top: Mark[]) => void): void {
  let top: Mark[];
  try {
    top = readMarks(change.view);
  } catch (err) {
    return err instanceof Damaged ? blocked(BAD_MARKS) : (() => { throw err; })();
  }
  const { num: catalog, dict: root } = change.view.root();
  const raw = root.raw('Outlines');
  let list = raw instanceof Ref && change.view.dict(raw) ? raw : null;
  if (!list) {
    list = change.add((change.view.dict(raw) ?? dict({ Type: name('Outlines') })).with({}));
    change.edit(catalog, { Outlines: list });
  }
  const before = markLinks(change.view, top, list.num);
  work(top);
  const text = (links: Record<string, Obj | undefined> | undefined): string => (links ? source(dict(links)) : '');
  for (const [id, links] of markLinks(change.view, top, list.num)) if (text(links) !== text(before.get(id))) change.edit(id, links);
  try {
    readMarks(change.view);
  } catch (err) {
    if (err instanceof Damaged) invalid('This makes too many bookmarks, or too many levels of them. Nothing was changed.');
    throw err;
  }
  change.bookmarksChanged = true;
}

function newMark(change: Pick<Change, 'add'>, entries: Record<string, Obj | undefined>, kids: Mark[] = []): Mark {
  const value = dict(entries);
  return { num: change.add(value).num, dict: value, kids };
}

/** The list a bookmark stands in, and its place there. */
function findMark(view: View, top: Mark[], id: string): { list: Mark[]; at: number; mark: Mark } {
  const num_ = idNumber(view, id);
  const search = (list: Mark[]): { list: Mark[]; at: number; mark: Mark } | undefined => {
    for (const [at, mark] of list.entries()) {
      const found = mark.num === num_ ? { list, at, mark } : search(mark.kids);
      if (found) return found;
    }
    return undefined;
  };
  return search(top) ?? invalid(CHANGED_SINCE);
}

function putMark(view: View, top: Mark[], mark: Mark, parent: string | null, before: string | null): void {
  const list = parent === null ? top : findMark(view, top, parent).mark.kids;
  const at = before === null ? list.length : list.findIndex((other) => view.id(other.num) === before);
  if (at < 0) invalid(CHANGED_SINCE);
  list.splice(at, 0, mark);
}

/** The place of a page the view shows at its top left corner. */
const markDest = (view: View, page: string, at: [number, number]): Obj[] => [view.ref(pageOf(view, page).num), name('XYZ'), at[0], at[1], null];

function addBookmark(change: Change, op: PdfOp & { kind: 'addBookmark' }): void {
  const entries = { Title: encodeText(op.title), Dest: markDest(change.view, op.page, op.at) };
  editMarks(change, (top) => putMark(change.view, top, newMark(change, entries), op.parent, op.before));
}

function changeBookmark(change: Change, op: PdfOp & { kind: 'changeBookmark' }): void {
  const { view } = change;
  const { bookmarks, bookmarksLocked } = bookmarkModel(view);
  if (bookmarksLocked) blocked(bookmarksLocked);
  const old = bookmarks.find((mark) => mark.id === op.id) ?? invalid(CHANGED_SINCE);
  const set: Record<string, Obj | undefined> = {};
  if (op.title !== undefined && op.title !== old.title) set.Title = encodeText(op.title);
  if (op.page !== undefined && op.at) Object.assign(set, { Dest: markDest(view, op.page, op.at), A: undefined });
  if (!Object.keys(set).length) return;
  change.edit(idNumber(view, op.id), set);
  change.bookmarksChanged = true;
}

function moveBookmark(change: Change, op: PdfOp & { kind: 'moveBookmark' }): void {
  const { view } = change;
  if (op.before === op.id) return;
  editMarks(change, (top) => {
    const { list, at, mark } = findMark(view, top, op.id);
    if (op.parent !== null && [mark.num, ...allMarks(mark.kids)].includes(idNumber(view, op.parent))) invalid('A bookmark cannot go below itself.');
    list.splice(at, 1);
    putMark(view, top, mark, op.parent, op.before);
  });
}
const allMarks = (marks: Mark[]): number[] => marks.flatMap((mark) => [mark.num, ...allMarks(mark.kids)]);

/** A bookmark to copy, with where it goes. */
interface MarkSource extends ReturnType<typeof markTarget> {
  dict: Dict;
  kids: MarkSource[];
}

function markSources(view: View): MarkSource[] {
  const find = destinations(view);
  const read = (marks: Mark[]): MarkSource[] => marks.map((mark) => ({ dict: mark.dict, ...markTarget(view, mark.dict, find), kids: read(mark.kids) }));
  return (view.markSources ??= read(readMarks(view)));
}

/**
 * The bookmarks of another file whose pages are here now. Actions other than a jump or an address stay behind.
 * `part`: only those of these pages (what stands below a left out one moves up), and the headings above them that go nowhere.
 */
function copyMarks(change: Pick<Change, 'add'>, from: View, pages: ReadonlyMap<number, Ref>, part = false): Mark[] {
  const copy = (marks: MarkSource[]): Mark[] =>
    marks.flatMap((mark) => {
      const { page, place, href } = mark;
      const to = page === undefined ? undefined : pages.get(page);
      const kids = copy(mark.kids);
      if (part && !to && (!kids.length || mark.dict.has('Dest') || mark.dict.has('SE') || (mark.dict.has('A') && href === undefined))) return kids;
      const color = from.numbers(mark.dict.raw('C'));
      return newMark(change, {
        Title: encodeText(decodeText(from.at(mark.dict, 'Title'))), F: from.number(mark.dict.raw('F'), 0) || undefined, C: color ?? undefined, Count: kids.length && isClosed(from, mark) ? -1 : undefined,
        Dest: to && [to, ...place!.map((v) => (v instanceof Name || typeof v === 'number' ? v : null))], A: href === undefined ? undefined : dict({ S: name('URI'), URI: new Str(href) }),
      }, kids);
    });
  try {
    return copy(markSources(from));
  } catch (err) {
    if (err instanceof Damaged) return [];
    throw err;
  }
}

// ===== OPS: MAKING FORM FIELDS =====

const FIELD_NAMES: Record<PdfNewField, string> = { text: 'Tx', check: 'Btn', combo: 'Ch', signature: 'Sig' };

/** The names of all fields. A new name has no dot: it stands for a group of fields. */
function checkFieldName(view: View, wanted: string): void {
  const known = new Set(view.list(view.dict(view.root().dict.raw('AcroForm'))?.raw('Fields')).map((ref) => decodeText(view.at(view.dict(ref), 'T'))));
  for (const content of readContents(view)) for (const field of content.fields) known.add(field.name);
  if (known.has(wanted)) invalid(`There is a field with the name “${wanted}” already.`);
}

const optionList = (options: string[]): Obj[] => options.map(encodeText);
const fieldDA = (size: number): Str => new Str(`/Helv ${num(size)} Tf 0 g`);

function addField(change: Change, op: PdfOp & { kind: 'addField' }): void {
  const { view } = change;
  if (xfaReason(view)) blocked(xfaReason(view)!);
  const page = pageOf(view, op.page);
  checkOnPage(view, page, op.rect);
  checkFieldName(view, op.name);
  if (op.type === 'combo' && !op.options?.length) invalid('A dropdown needs at least one entry.');
  const flags = (op.required ? FIELD_REQUIRED : 0) | (op.type === 'combo' ? CHOICE_COMBO : 0) | (op.type === 'text' && op.multiline ? TEXT_MULTILINE : 0);
  const typed = op.type === 'text' || op.type === 'combo';
  const ref = addAnnot(change, page, {
    Subtype: name('Widget'), FT: name(FIELD_NAMES[op.type]), Ff: flags || undefined, T: encodeText(op.name), TU: op.label ? encodeText(op.label) : undefined, Rect: roundAll(op.rect),
    MK: dict({ R: op.rotate || undefined, ...(op.type === 'signature' ? {} : { BC: [0.4, 0.4, 0.4] }), ...(op.type === 'check' ? { CA: new Str('4') } : {}) }),
    BS: dict({ W: 1, S: name('S') }), DA: typed ? fieldDA(op.size ?? 11) : op.type === 'check' ? new Str('/ZaDb 0 Tf 0 g') : undefined,
    Opt: op.type === 'combo' ? optionList(op.options!) : undefined, ...(op.type === 'check' ? { V: name('Off'), AS: name('Off') } : {}),
  }, null, {});
  const root = change.view.root();
  const form = view.dict(root.dict.raw('AcroForm')) ?? dict({});
  const resources = view.dict(form.raw('DR')) ?? dict({});
  const fonts = view.dict(resources.raw('Font')) ?? dict({});
  const more: Record<string, Obj> = {};
  if (typed && !fonts.has('Helv')) more.Helv = standardFont('Helv').font;
  if (op.type === 'check' && !fonts.has('ZaDb')) more.ZaDb = dict({ Type: name('Font'), Subtype: name('Type1'), BaseFont: name('ZapfDingbats') });
  change.edit(root.num, { AcroForm: form.with({ Fields: [...view.list(form.raw('Fields')), ref], ...(form.has('DA') ? {} : { DA: fieldDA(0) }), DR: resources.with({ Font: fonts.with(more) }) }) });
  drawField(change, ref.num);
}

/** The look of a field FileStudio made, from its own values. */
function drawField(change: Change, id: number, picture?: PdfTextPicture): void {
  const { view } = change;
  const field = { num: id, widgets: [id] };
  const { type, flags } = fieldType(view, id);
  const box = view.dict(view.object(id))!;
  const angle = view.number(view.dict(box.raw('MK'))?.raw('R'), 0);
  const [width, height] = upright(view.rect(box.raw('Rect'))!, angle);
  if (type === 'text' || type === 'combo') {
    change.edit(id, { AP: undefined }); // (or the old frame would stay)
    const drawn = picture && { ref: addPicture(change, picture.data).ref, width: picture.width, height: picture.height };
    return fieldLook(change, field, id, readField(change.view, field, new Map()), flags, drawn ?? null);
  }
  const look = (content: string, resources: Record<string, Obj | undefined> = {}): Ref => change.add(drawing(content, [0, 0, width, height], resources, rotation(angle)));
  if (type === 'check') {
    const frame = boxLook(view, box, width, height).content;
    const side = Math.min(width, height);
    const at = (x: number, y: number): string => `${num(width / 2 + (x - 0.5) * side)} ${num(height / 2 + (y - 0.5) * side)}`;
    const tick = `q 0 0 0 RG ${num(side / 9)} w 1 J 1 j ${at(0.24, 0.5)} m ${at(0.43, 0.28)} l ${at(0.77, 0.74)} l S Q`;
    change.edit(id, { AP: dict({ N: dict({ Yes: look(`${frame}${tick}`), Off: look(frame) }) }) });
    return;
  }
  // The place for a signature: a frame, a line to write on, and what it is for.
  const words = width >= 60 && height >= 24 ? `\nBT 0.4 0.4 0.4 rg /Helv 7 Tf 6 5 Td (Signature) Tj ET q 0.4 0.4 0.4 RG 0.7 w 6 14 m ${num(width - 6)} 14 l S Q` : '';
  change.edit(id, { AP: dict({ N: look(`q 0.4 0.4 0.4 RG 0.7 w [3 2] 0 d 0.35 0.35 ${num(width - 0.7)} ${num(height - 0.7)} re S Q${words}`, { Font: dict({ Helv: standardFont('Helv').font }) }) }) });
}

/** A field that FileStudio made, with its page. */
function ownField(view: View, id: string): { num: number; page: PageNode; info: PdfFieldInfo; dict: Dict } {
  const num_ = idNumber(view, id);
  const page = view.pages().find((p) => view.annots(p.num).includes(num_)) ?? invalid(CHANGED_SINCE);
  const field = isName(view.at(view.dict(view.object(num_)), 'Subtype'), 'Widget') ? fieldOf(view, num_) : null;
  if (!field) return invalid(CHANGED_SINCE);
  if (!isOwnField(view, field)) blocked('This field was made by another program. FileStudio can fill it in, but not move, change or delete it.');
  return { num: num_, page, info: readField(view, field, new Map([[num_, page.num]])), dict: view.dict(view.object(num_))! };
}

function changeField(change: Change, op: PdfOp & { kind: 'changeField' }): void {
  const { view } = change;
  const { num: id, page, info, dict: old } = ownField(view, op.id);
  const set: Record<string, Obj | undefined> = {};
  if (op.name !== undefined && op.name !== info.name) {
    checkFieldName(view, op.name);
    set.T = encodeText(op.name);
  }
  if (op.label !== undefined && op.label !== (info.label ?? '')) set.TU = op.label ? encodeText(op.label) : undefined;
  let { flags } = fieldType(view, id);
  if (op.required !== undefined) flags = op.required ? flags | FIELD_REQUIRED : flags & ~FIELD_REQUIRED;
  let draw = false;
  const typed = info.type === 'text' || info.type === 'combo';
  if (info.type === 'text' && op.multiline !== undefined && op.multiline !== !!info.multiline) {
    if (!op.multiline && info.value.includes('\n')) invalid('The field has a text of several lines. Shorten the text first.');
    flags ^= TEXT_MULTILINE;
    draw = true;
  }
  if (flags !== view.number(old.raw('Ff'), 0)) set.Ff = flags || undefined;
  if (typed && op.size !== undefined && op.size !== info.size) {
    set.DA = fieldDA(op.size);
    draw = true;
  }
  if (info.type === 'combo' && op.options && JSON.stringify(op.options) !== JSON.stringify(info.options!.map((o) => o.value))) {
    if (!op.options.length) invalid('A dropdown needs at least one entry.');
    Object.assign(set, { Opt: optionList(op.options), I: undefined });
    if (info.value && !op.options.includes(info.value)) set.V = undefined;
    draw = true;
  }
  if (op.rect && op.rect.some((v, i) => v !== info.boxes[0].rect[i])) {
    checkOnPage(view, page, op.rect);
    set.Rect = roundAll(op.rect);
    draw = true;
  }
  if (!Object.keys(set).length) return;
  change.edit(id, set);
  if (draw) drawField(change, id, op.picture);
  change.touched.add(page.num);
}

function moveFields(change: Change, ids: string[], dx: number, dy: number): void {
  if (!dx && !dy) return;
  for (const id of ids) {
    const { num: num_, page, info } = ownField(change.view, id);
    const rect = info.boxes[0].rect.map((v, i) => round(v + (i % 2 ? dy : dx))) as PdfRect;
    checkOnPage(change.view, page, rect);
    change.edit(num_, { Rect: rect });
    change.touched.add(page.num);
  }
}

function deleteFields(change: Change, ids: string[]): void {
  for (const id of ids) {
    const { view } = change;
    const { num: num_, page } = ownField(view, id);
    const without = (list: Obj | undefined): Obj[] => view.list(list).filter((item) => !(item instanceof Ref && item.num === num_));
    setAnnots(change, page.num, without(view.dict(view.object(page.num))?.raw('Annots')));
    const root = change.view.root();
    const form = view.dict(root.dict.raw('AcroForm'));
    if (form) change.edit(root.num, { AcroForm: form.with({ Fields: without(form.raw('Fields')) }) });
  }
}

const plainBytes = (buf: Buffer): Uint8Array => new Uint8Array(buf.buffer, buf.byteOffset, buf.byteLength);

// ===== OPS: DOCUMENT PROPERTIES =====
// They can stand in two places: the info dictionary, and a description in XML (XMP) that newer programs and archive files (PDF/A)
// use. Both have to say the same. The XML is changed as text: only the elements of the changed properties are taken out and written new.

const PROPERTIES = { title: 'Title', author: 'Author', subject: 'Subject', keywords: 'Keywords' } as const;
const PROPERTY_KEYS = Object.keys(PROPERTIES) as (keyof PdfProperties)[];
const NS_DC = 'http://purl.org/dc/elements/1.1/';
const NS_PDF = 'http://ns.adobe.com/pdf/1.3/';
const NS_RDF = 'http://www.w3.org/1999/02/22-rdf-syntax-ns#';
const XMP_NAMES: Record<keyof PdfProperties, [space: string, name: string]> = { title: [NS_DC, 'title'], author: [NS_DC, 'creator'], subject: [NS_DC, 'description'], keywords: [NS_PDF, 'Keywords'] };

const xmlText = (text: string): string => text.replace(/[&<>"']/g, (c) => `&#${c.charCodeAt(0)};`);
const plainXml = (xml: string): string =>
  xml.replace(/<[^<>]*>/g, '').replace(/&(?:#(\d{1,7})|#x([\da-f]{1,6})|(lt|gt|amp|quot|apos));/gi, (all, dec, hex, word) => {
    const code = dec ? Number(dec) : hex ? parseInt(hex, 16) : { lt: 60, gt: 62, amp: 38, quot: 34, apos: 39 }[String(word).toLowerCase()];
    return code && code <= 0x10ffff ? String.fromCodePoint(code) : all;
  }).trim();

/** The XML description, or null when the file has none. Undefined: FileStudio cannot read it safely. */
function readXmp(view: View): { num: number; stream: Stream; text: string } | null | undefined {
  const ref = view.root().dict.raw('Metadata');
  const stream = view.value(ref);
  if (stream === null) return null;
  try {
    const data = stream instanceof Stream && ref instanceof Ref ? unpack(stream, (v) => view.value(v), 4_000_000) : null;
    if (!data) return undefined;
    const text = new TextDecoder('utf-8', { fatal: true, ignoreBOM: true }).decode(data);
    const spaces = new Map<string, string>();
    for (const [, prefix, a, b] of text.matchAll(XMLNS)) {
      if ((spaces.get(prefix) ?? a ?? b) !== (a ?? b) || spaces.size > 200) return undefined;
      spaces.set(prefix, a ?? b);
    }
    // (comments, CDATA and a DOCTYPE could hide what a search in the text finds)
    return !text.includes('<!') && /<\/[\w.-]+:RDF\s*>/.test(text) ? { num: (ref as Ref).num, stream: stream as Stream, text } : undefined;
  } catch {
    return undefined; // (not UTF-8, or not unpacked)
  }
}
const XMLNS = /xmlns:([\w.-]+)\s*=\s*(?:"([^"<]*)"|'([^'<]*)')/g;
/** The prefixes a namespace has in the XML. */
const prefixesOf = (text: string, space: string): string[] => [...new Set([...text.matchAll(XMLNS)].filter((m) => (m[2] ?? m[3]) === space).map((m) => m[1]))];
const escaped = (text: string): string => text.replace(/[.-]/g, '\\$&');
/** Where the elements with this name stand, and what is in them. */
function elementsOf(text: string, tag: string): { from: number; to: number; inner: string }[] {
  const out: { from: number; to: number; inner: string }[] = [];
  const start = new RegExp(`<${escaped(tag)}(?:\\s(?:[^<>"']|"[^"<]*"|'[^'<]*')*)?>`, 'g');
  for (let m = start.exec(text); m; m = start.exec(text)) {
    const empty = m[0].endsWith('/>');
    const inner = m.index + m[0].length;
    const end = empty ? inner : text.indexOf(`</${tag}`, inner);
    const to = empty ? inner : text.indexOf('>', end) + 1;
    if (end < 0 || !to) break;
    out.push({ from: m.index, to, inner: text.slice(inner, end) });
    start.lastIndex = to;
  }
  return out;
}
const attributeOf = (tag: string): RegExp => new RegExp(`\\s${escaped(tag)}\\s*=\\s*(?:"([^"]*)"|'([^']*)')`, 'g');

function xmpValue(text: string, key: keyof PdfProperties): string {
  const [space, local] = XMP_NAMES[key];
  for (const prefix of prefixesOf(text, space)) {
    const inner = elementsOf(text, `${prefix}:${local}`)[0]?.inner;
    if (inner !== undefined) {
      const items = [...inner.matchAll(/<[\w.-]+:li(?:\s[^<>]*)?>([^<]*)</g)];
      if (!items.length) return plainXml(inner);
      if (key === 'author') return items.map((m) => plainXml(m[1])).join('; ');
      return plainXml((items.find((m) => m[0].includes('x-default')) ?? items[0])[1]);
    }
    const value = attributeOf(`${prefix}:${local}`).exec(text);
    if (value) return plainXml(value[1] ?? value[2]);
  }
  return '';
}

function readProperties(view: View): PdfProperties {
  const info = view.dict(view.info());
  const xmp = readXmp(view);
  const read = (key: keyof PdfProperties): string => (view.at(info, PROPERTIES[key]) instanceof Str ? decodeText(view.at(info, PROPERTIES[key])).trim() : xmp ? xmpValue(xmp.text, key) : '');
  return { title: read('title'), author: read('author'), subject: read('subject'), keywords: read('keywords') };
}

/** The properties for the page; with errors in them, only they are locked. */
function propertyModel(view: View): Pick<PdfEditModel, 'properties' | 'propertiesLocked'> {
  try {
    return { properties: readProperties(view) };
  } catch (err) {
    if (!(err instanceof Damaged)) throw err;
    return { properties: { title: '', author: '', subject: '', keywords: '' }, propertiesLocked: 'The properties of this PDF have errors. FileStudio does not change them.' };
  }
}

/** The description with other values for these properties. */
function changeXmp(text: string, values: Partial<PdfProperties>): string {
  const [rdf] = prefixesOf(text, NS_RDF);
  let out = text;
  const drop = (space: string, local: string): void => {
    for (const prefix of prefixesOf(text, space)) {
      const found = elementsOf(out, `${prefix}:${local}`);
      out = [...found, { from: out.length }].map(({ from }, i) => out.slice(found[i - 1]?.to ?? 0, from)).join('');
      out = out.replace(/<[\w.:-]+\s(?:[^<>"']|"[^"<]*"|'[^'<]*')*>/g, (tag) => tag.replace(attributeOf(`${prefix}:${local}`), ''));
    }
  };
  const lines: string[] = [];
  for (const key of PROPERTY_KEYS) {
    const value = values[key];
    if (value === undefined) continue;
    drop(...XMP_NAMES[key]);
    if (key === 'keywords') drop(NS_DC, 'subject');
    if (!value) continue;
    const list = (kind: string, items: string[]): string => `<${rdf}:${kind}>${items.map((item) => `<${rdf}:li${kind === 'Alt' ? ' xml:lang="x-default"' : ''}>${xmlText(item)}</${rdf}:li>`).join('')}</${rdf}:${kind}>`;
    if (key === 'title') lines.push(`<dc:title>${list('Alt', [value])}</dc:title>`);
    else if (key === 'subject') lines.push(`<dc:description>${list('Alt', [value])}</dc:description>`);
    else if (key === 'author') lines.push(`<dc:creator>${list('Seq', [value])}</dc:creator>`);
    else lines.push(`<pdf:Keywords>${xmlText(value)}</pdf:Keywords>`, `<dc:subject>${list('Bag', value.split(/[,;]/).map((word) => word.trim()).filter(Boolean))}</dc:subject>`);
  }
  if (!lines.length) return out;
  const about = new RegExp(`\\s${escaped(rdf)}:about\\s*=\\s*("[^"]*"|'[^']*')`).exec(out)?.[1] ?? '""';
  const end = [...out.matchAll(new RegExp(`</${escaped(rdf)}:RDF\\s*>`, 'g'))].at(-1)!.index;
  return `${out.slice(0, end)}<${rdf}:Description ${rdf}:about=${about} xmlns:dc="${NS_DC}" xmlns:pdf="${NS_PDF}">${lines.join('')}</${rdf}:Description>\n${out.slice(end)}`;
}

function setProperties(change: Change, op: PdfOp & { kind: 'setProperties' }): void {
  const { view } = change;
  const { properties: now, propertiesLocked } = propertyModel(view);
  if (propertiesLocked) return blocked(propertiesLocked);
  const keys = PROPERTY_KEYS.filter((key) => op[key] !== undefined && op[key] !== now[key]);
  if (!keys.length) return;
  const xmp = readXmp(view);
  if (xmp !== null) {
    const values = Object.fromEntries(keys.map((key) => [key, op[key]]));
    const text = xmp && prefixesOf(xmp.text, NS_RDF).length === 1 ? changeXmp(xmp.text, values) : '';
    // What is written has to be read again as it was meant: else the XML has a form FileStudio does not know.
    if (!text || PROPERTY_KEYS.some((key) => xmpValue(text, key) !== (values[key] ?? xmpValue(xmp!.text, key)))) return blocked('This PDF has a description (XMP) FileStudio cannot change safely, so its properties stay as they are.');
    const data = Buffer.from(text, 'utf8');
    change.set(xmp!.num, new Stream(xmp!.stream.dict.with({ Filter: undefined, DecodeParms: undefined, Length: data.length }), data));
  }
  const changes = Object.fromEntries(keys.map((key) => [PROPERTIES[key], op[key] ? encodeText(op[key]) : undefined]));
  const ref = view.info();
  if (ref instanceof Ref && view.value(ref) instanceof Dict) change.edit(ref.num, changes);
  else change.set(TRAILER, dict({ Info: change.add((view.dict(ref) ?? dict({})).with(changes)) }));
  change.propertiesChanged = true;
}

// ===== CHECKING AN OP =====

const LIMIT = { ids: 20_000, points: 150_000, text: 100_000, author: 200, stamp: 300, title: 1000, files: 200, options: 1000 };

type Raw = Record<string, unknown>;
const oneOf = <T extends string | number>(value: unknown, ...allowed: T[]): T => (allowed.includes(value as T) ? (value as T) : invalid());
/** Rounded as it is written, so that the open document and the saved file have the same numbers. */
const numberIn = (value: unknown, min: number, max: number): number => (typeof value === 'number' && value >= min && value <= max ? round(value) : invalid());
const place = (value: unknown): number => numberIn(value, -1e6, 1e6);
const textOf = (value: unknown, max: number): string => (typeof value === 'string' && value.length <= max && !value.includes('\0') ? value : invalid());
const idText = (value: unknown): string => (typeof value === 'string' && /^\d{1,7}R\d{0,5}$/.test(value) ? value : invalid());
const idList = (value: unknown): string[] => (Array.isArray(value) && value.length > 0 && value.length <= LIMIT.ids ? value.map(idText) : invalid());
const places = (value: unknown, min: number): number[] => (Array.isArray(value) && value.length >= min && value.length <= LIMIT.points ? value.map(place) : invalid());
const flag = (value: unknown): boolean => (typeof value === 'boolean' ? value : invalid());
const bytesOf = (value: unknown): Uint8Array => (value instanceof Uint8Array && value.length > 0 ? value : invalid());
const colorOf = (value: unknown): PdfColor => {
  if (!Array.isArray(value) || value.length !== 3) return invalid();
  return value.map((v) => numberIn(v, 0, 1)) as PdfColor;
};
const rectOf = (value: unknown): PdfRect => {
  const [x1, y1, x2, y2, more] = places(value, 4);
  return more === undefined && x2 - x1 >= 1 && y2 - y1 >= 1 ? [x1, y1, x2, y2] : invalid();
};
const pictureOf = (value: unknown): PdfTextPicture => {
  if (typeof value !== 'object' || value === null) return invalid();
  const { data, width, height } = value as Raw;
  return { data: bytesOf(data), width: numberIn(width, 0.1, 20_000), height: numberIn(height, 0.1, 20_000) };
};

/** Only the optional keys that are set. */
function optional<T extends object>(raw: Raw, checks: { [K in keyof T]-?: (value: unknown) => T[K] }): Partial<T> {
  const out: Partial<T> = {};
  for (const key of Object.keys(checks) as (keyof T & string)[]) if (raw[key] !== undefined) out[key] = checks[key](raw[key]);
  return out;
}
const STAMP = { author: (v: unknown) => textOf(v, LIMIT.author), date: (v: unknown) => (Number.isInteger(v) && (v as number) >= 0 && (v as number) < 253402300800000 ? (v as number) : invalid()) };
const STYLE = {
  size: (v: unknown) => numberIn(v, 1, 1000),
  font: (v: unknown) => oneOf<PdfFont>(v, 'sans', 'serif', 'mono'),
  bold: flag,
  italic: flag,
  align: (v: unknown) => oneOf(v, ...ALIGN),
};
const opacityOf = (v: unknown): number => numberIn(v, 0.05, 1);
const widthOf = (v: unknown): number => numberIn(v, 0.1, 100);
const noteText = (v: unknown): string => textOf(v, LIMIT.text);
const angleOf = (v: unknown): number => oneOf(v, 0, 90, 180, 270);
const pointsOf = (v: unknown): number[] => (Array.isArray(v) && v.length === 4 ? v.map(place) : invalid());
const fillOf = (v: unknown): PdfColor | null => (v === null ? null : colorOf(v));
const quadsOf = (value: unknown): number[] => {
  const quads = places(value, 8);
  return quads.length % 8 ? invalid() : quads;
};
const hrefOf = (v: unknown): string => pdfLinkAddress(textOf(v, 10_000)) ?? invalid('This is not an address FileStudio can link to. Use a web address (https://…) or an e-mail address (mailto:…).');
const TARGET = { href: hrefOf, to: idText };
/** Checks the text of a stamp: a few short lines, the first one is not empty. */
function checkStampText(text: string): string {
  if (!text.split('\n')[0].trim()) return invalid('A stamp needs a text in its first line.');
  if (text.length > LIMIT.stamp || text.split('\n').length > 4) return invalid(`A stamp has at most 4 lines and ${LIMIT.stamp} characters.`);
  return text;
}

const pairOf = (v: unknown): [number, number] => (Array.isArray(v) && v.length === 2 ? [place(v[0]), place(v[1])] : invalid());
const idOrNull = (v: unknown): string | null => (v === null ? null : idText(v));
const titleOf = (v: unknown): string => textOf(v, LIMIT.title).replace(/\s+/g, ' ').trim() || invalid('A bookmark needs a title.');
function newName(v: unknown): string {
  const text = textOf(v, 200).trim();
  if (!text || /[.\x00-\x1f]/.test(text)) return invalid('A field needs a name without a dot.');
  return text;
}
const optionsOf = (v: unknown): string[] => {
  if (!Array.isArray(v) || v.length > LIMIT.options) return invalid();
  const list = v.map((item) => textOf(item, 500).replace(/\s+/g, ' ').trim());
  return list.includes('') || new Set(list).size !== list.length ? invalid('Every entry of a dropdown needs a text of its own.') : list;
};
/** One line without spaces at its ends, so that it is read again as it was typed. */
const propertyOf = (v: unknown): string => textOf(v, 5000).replace(/[\s\x00-\x1f]+/g, ' ').trim();
const FIELD_LOOK = { label: (v: unknown) => textOf(v, 1000).trim(), required: flag, multiline: flag, size: (v: unknown) => numberIn(v, 0, 144), options: optionsOf };

function parseOp(raw: Raw): PdfOp {
  const kind = oneOf(raw.kind, ...PDF_OPS);
  switch (kind) {
    case 'setField': {
      const value = typeof raw.value === 'boolean' ? raw.value : Array.isArray(raw.value) && raw.value.length <= LIMIT.ids ? raw.value.map(noteText) : noteText(raw.value);
      return { kind, id: idText(raw.id), value, ...optional<{ picture: PdfTextPicture }>(raw, { picture: pictureOf }) };
    }
    case 'addMarkup': {
      const more = (v: unknown): { page: string; quads: number[] }[] => (Array.isArray(v) && v.length <= 2000 ? v.map((part: Raw | null) => ({ page: idText(part?.page), quads: quadsOf(part?.quads) })) : invalid());
      return { kind, page: idText(raw.page), style: oneOf(raw.style, 'highlight', 'underline', 'strikeout'), quads: quadsOf(raw.quads), color: colorOf(raw.color), ...optional(raw, { more, opacity: opacityOf, text: noteText, ...STAMP }) };
    }
    case 'addText':
      return { kind, page: idText(raw.page), rect: rectOf(raw.rect), text: noteText(raw.text), color: colorOf(raw.color), ...optional(raw, { rotate: angleOf, picture: pictureOf, ...STYLE, ...STAMP }) };
    case 'addInk': {
      if (!Array.isArray(raw.paths) || !raw.paths.length || raw.paths.length > 10_000) return invalid();
      const paths = raw.paths.map((path) => places(path, 2));
      if (paths.some((path) => path.length % 2)) return invalid();
      return { kind, page: idText(raw.page), paths, color: colorOf(raw.color), width: widthOf(raw.width), ...optional(raw, { opacity: opacityOf, text: noteText, ...STAMP }) };
    }
    case 'addImage':
      return { kind, page: idText(raw.page), rect: rectOf(raw.rect), data: bytesOf(raw.data), ...optional(raw, { rotate: angleOf, text: noteText, ...STAMP }) };
    case 'addNote': {
      const at = places(raw.at, 2);
      if (at.length !== 2) return invalid();
      return { kind, page: idText(raw.page), at: [at[0], at[1]], text: noteText(raw.text), ...optional(raw, { color: colorOf, ...STAMP }) };
    }
    case 'addShape':
      return { kind, page: idText(raw.page), shape: oneOf<PdfShape>(raw.shape, 'rect', 'ellipse', 'line', 'arrow'), points: pointsOf(raw.points), color: colorOf(raw.color), width: widthOf(raw.width), ...optional(raw, { opacity: opacityOf, fill: fillOf, text: noteText, ...STAMP }) };
    case 'addStamp': {
      const at = places(raw.at, 2);
      if (at.length !== 2) return invalid();
      return { kind, page: idText(raw.page), at: [at[0], at[1]], text: checkStampText(splitText(noteText(raw.text))), color: colorOf(raw.color), ...optional(raw, { rotate: angleOf, picture: pictureOf, ...STAMP }) };
    }
    case 'addLink':
      if ((raw.href === undefined) === (raw.to === undefined)) return invalid();
      return { kind, page: idText(raw.page), rect: rectOf(raw.rect), ...optional(raw, { quads: quadsOf, ...TARGET, ...STAMP }) };
    case 'changeAnnot':
      if (raw.href !== undefined && raw.to !== undefined) return invalid();
      return { kind, id: idText(raw.id), ...optional(raw, { text: noteText, color: colorOf, opacity: opacityOf, width: widthOf, rect: rectOf, points: pointsOf, fill: fillOf, ...TARGET, picture: pictureOf, ...STYLE, ...STAMP }) };
    case 'moveAnnots':
      return { kind, ids: idList(raw.ids), dx: place(raw.dx), dy: place(raw.dy) };
    case 'deleteAnnots':
      return { kind, ids: idList(raw.ids) };
    case 'rotatePages':
      return { kind, pages: idList(raw.pages), by: oneOf(raw.by, 90, 180, 270) };
    case 'deletePages':
      return { kind, pages: idList(raw.pages) };
    case 'movePages':
      return { kind, pages: idList(raw.pages), before: raw.before === null ? null : idText(raw.before) };
    case 'insertPages': {
      const take = (v: unknown): number[] => (Array.isArray(v) && v.length > 0 && v.length <= LIMIT.ids && v.every((i) => Number.isInteger(i) && i >= 0) ? (v as number[]) : invalid());
      return { kind, data: bytesOf(raw.data), before: raw.before === null ? null : idText(raw.before), ...optional<{ take: number[] }>(raw, { take }) };
    }
    case 'addPage':
      return { kind, like: idText(raw.like), before: raw.before === null ? null : idText(raw.before) };
    case 'duplicatePages':
      return { kind, pages: idList(raw.pages) };
    case 'addNumbers':
      if (!Number.isInteger(raw.start)) return invalid();
      return { kind, pages: idList(raw.pages), format: oneOf(raw.format, ...NUMBER_FORMATS), start: numberIn(raw.start, 0, 999_999), place: oneOf(raw.place, ...NUMBER_PLACES), size: numberIn(raw.size, 4, 72), color: colorOf(raw.color) };
    case 'addWatermark': {
      const text = textOf(raw.text, 200);
      if (!text.trim() || /[\r\n]/.test(text)) return invalid('A watermark needs a text of one line.');
      return { kind, pages: idList(raw.pages), text, color: colorOf(raw.color), opacity: opacityOf(raw.opacity), diagonal: flag(raw.diagonal), scale: numberIn(raw.scale, 0.1, 1), ...optional<{ picture: PdfTextPicture }>(raw, { picture: pictureOf }) };
    }
    case 'addHeader': {
      const three = <T>(v: unknown, check: (item: unknown) => T): T[] => (Array.isArray(v) && v.length === 3 ? v.map(check) : invalid());
      const texts = three(raw.texts, (v) => textOf(v, 300));
      if (!texts.some((text) => text.trim()) || texts.some((text) => /[\x00-\x1f]/.test(text))) return invalid('A header or footer needs a text of one line.');
      const pictures = (v: unknown): (PdfTextPicture | null)[] => three(v, (item) => (item === null ? null : pictureOf(item)));
      const op = { kind, pages: idList(raw.pages), where: oneOf<'header' | 'footer'>(raw.where, 'header', 'footer'), texts, size: numberIn(raw.size, 4, 72), color: colorOf(raw.color), ...optional<{ pictures: (PdfTextPicture | null)[] }>(raw, { pictures }) };
      if (op.pictures?.some((picture, i) => picture && /\{pages?\}/.test(texts[i]))) return invalid('FileStudio cannot write the page number together with these letters. Put {page} in another part of the line.');
      return op;
    }
    case 'removeMarks':
      return { kind, what: oneOf(raw.what, ...PAGE_MARKS) };
    case 'addBookmark':
      return { kind, title: titleOf(raw.title), page: idText(raw.page), at: pairOf(raw.at), parent: idOrNull(raw.parent), before: idOrNull(raw.before) };
    case 'changeBookmark':
      if ((raw.page === undefined) !== (raw.at === undefined)) return invalid();
      return { kind, id: idText(raw.id), ...optional(raw, { title: titleOf, page: idText, at: pairOf }) };
    case 'moveBookmark':
      return { kind, id: idText(raw.id), parent: idOrNull(raw.parent), before: idOrNull(raw.before) };
    case 'deleteBookmark':
      return { kind, id: idText(raw.id) };
    case 'addReply':
      return { kind, id: idText(raw.id), text: noteText(raw.text), ...optional(raw, STAMP) };
    case 'insertFiles': {
      if (!Array.isArray(raw.files) || !raw.files.length || raw.files.length > LIMIT.files) return invalid();
      const files = raw.files.map((file: Raw | null) => ({ type: oneOf<PdfNewFile['type']>(file?.type, 'pdf', 'picture'), name: textOf(file?.name, 300).replace(/\s+/g, ' ').trim() || invalid(), data: bytesOf(file?.data) }));
      const size = raw.size === null ? null : pairOf(raw.size);
      const margin = numberIn(raw.margin, 0, 200);
      if (size?.some((v) => v < MIN_PAGE + margin * 2 || v > 14_400)) return invalid('The margin is too large for this page.');
      return { kind, files, before: idOrNull(raw.before), size, margin, bookmarks: flag(raw.bookmarks) };
    }
    case 'cropPages': {
      const margins = pointsOf(raw.margins);
      return margins.some((v) => v < 0) ? invalid() : { kind, pages: idList(raw.pages), margins: margins as [number, number, number, number] };
    }
    case 'uncropPages':
      return { kind, pages: idList(raw.pages) };
    case 'addField':
      return { kind, page: idText(raw.page), type: oneOf<PdfNewField>(raw.type, 'text', 'check', 'combo', 'signature'), rect: rectOf(raw.rect), name: newName(raw.name), ...optional(raw, { ...FIELD_LOOK, rotate: angleOf }) };
    case 'changeField':
      return { kind, id: idText(raw.id), ...optional(raw, { ...FIELD_LOOK, name: newName, rect: rectOf, picture: pictureOf }) };
    case 'moveFields':
      return { kind, ids: idList(raw.ids), dx: place(raw.dx), dy: place(raw.dy) };
    case 'deleteFields':
      return { kind, ids: idList(raw.ids) };
    case 'flatten':
      return { kind, comments: flag(raw.comments), fields: flag(raw.fields) };
    case 'setProperties':
      return { kind, ...optional<PdfProperties>(raw, { title: propertyOf, author: propertyOf, subject: propertyOf, keywords: propertyOf }) };
  }
}

/** They give pages another place in the file. */
const MOVES_PAGES: ReadonlySet<PdfOp['kind']> = new Set(['deletePages', 'movePages', 'insertPages', 'addPage', 'duplicatePages', 'insertFiles']);

function runOp(change: Change, op: PdfOp): void {
  if (MOVES_PAGES.has(op.kind)) pinLinks(change);
  switch (op.kind) {
    case 'setField': return setField(change, op);
    case 'addMarkup': return addMarkup(change, op);
    case 'addText': return addText(change, op);
    case 'addInk': return addInk(change, op);
    case 'addImage': return addImage(change, op);
    case 'addNote': return addNote(change, op);
    case 'changeAnnot': return changeAnnot(change, op);
    case 'moveAnnots': return moveAnnots(change, [...new Set(op.ids)], op.dx, op.dy);
    case 'deleteAnnots': return deleteAnnots(change, [...new Set(op.ids)]);
    case 'rotatePages': return rotatePages(change, op.pages, op.by);
    case 'deletePages': return deletePages(change, op.pages);
    case 'movePages': return movePages(change, op.pages, op.before);
    case 'insertPages': return insertPages(change, op);
    case 'addShape': return addShape(change, op);
    case 'addStamp': return addStamp(change, op);
    case 'addLink': return addLink(change, op);
    case 'addPage': return addPage(change, op.like, op.before);
    case 'duplicatePages': return duplicatePages(change, op.pages);
    case 'addNumbers': return addNumbers(change, op);
    case 'addWatermark': return addWatermark(change, op);
    case 'addHeader': return addHeader(change, op);
    case 'removeMarks': return setMarks(change, op.what, new Set(), () => invalid());
    case 'addBookmark': return addBookmark(change, op);
    case 'changeBookmark': return changeBookmark(change, op);
    case 'moveBookmark': return moveBookmark(change, op);
    case 'deleteBookmark': return editMarks(change, (top) => {
      const { list, at } = findMark(change.view, top, op.id);
      list.splice(at, 1);
    });
    case 'addReply': return addReply(change, op);
    case 'insertFiles': return insertFiles(change, op);
    case 'cropPages': return cropPages(change, op.pages, op.margins);
    case 'uncropPages': return uncropPages(change, op.pages);
    case 'addField': return addField(change, op);
    case 'changeField': return changeField(change, op);
    case 'moveFields': return moveFields(change, [...new Set(op.ids)], op.dx, op.dy);
    case 'deleteFields': return deleteFields(change, [...new Set(op.ids)]);
    case 'setProperties': return setProperties(change, op);
    case 'flatten': return flatten(change, op);
  }
}

// ===== OPENING, BUILDING, CHECKING =====

/** Opens a file as a base for changes; refuses what cannot be changed safely. */
function openView(bytes: Uint8Array): View {
  const file = new PdfFile(bytes);
  if (file.encrypted) blocked('This PDF is protected (encrypted). FileStudio can show it, but not change it.');
  const view = new View(file, new Map());
  const root = view.root().dict;
  if (root.has('Perms')) blocked('This PDF is digitally signed or has special rights from Adobe. A change would break them.');
  const pages = view.pages();
  if (!pages.length) throw new Damaged('no pages');
  if (view.number(view.dict(root.raw('Pages'))?.raw('Count'), -1) !== pages.length) throw new Damaged('wrong number of pages');
  const signed = 'This PDF is digitally signed. A change would make the signature invalid.';
  const seen = new Set<number>();
  const walk = (ref: Obj, depth = 0): void => {
    if (depth > MAX_DEPTH) throw new Damaged('nested too deeply');
    if (ref instanceof Ref) {
      if (seen.has(ref.num)) return;
      seen.add(ref.num);
    }
    const field = view.dict(ref);
    if (!field) return;
    if (isName(view.at(field, 'FT'), 'Sig') && view.at(field, 'V') !== null) blocked(signed);
    if (seen.size < 200_000) for (const kid of view.list(field.raw('Kids'))) walk(kid, depth + 1);
  };
  for (const field of view.list(view.dict(root.raw('AcroForm'))?.raw('Fields'))) walk(field);
  // A signature a field does not lead to. The bytes it covers are always written like this, outside of packed objects.
  if (file.buf.includes('/ByteRange')) blocked(signed);
  // Every page can be read, and its list of comments too: a problem shows up now and not in the middle of an edit.
  let annots = 0;
  for (const page of pages) {
    view.pageBox(page);
    const list = view.annots(page.num);
    if ((annots += list.length) > MAX_ANNOTS) blocked('This PDF has too many comments and form fields to be edited here.');
    for (const id of list) if (id !== null) view.object(id);
    // What the page draws with: a broken reference in it must be known before new objects get their numbers.
    const resources = view.pageValue(page, 'Resources');
    if (resources instanceof Dict) for (const value of resources.map.values()) view.value(value);
  }
  return view;
}

/** The new objects that have to be written: they differ from the file and something in use leads to them. */
function changedObjects(view: View): [num: number, value: Obj][] {
  const { file, changed } = view;
  const out: [number, Obj][] = [];
  const seen = new Set<number>();
  const queue: number[] = [];
  const see = (value: Obj): void => eachRef(value, (ref) => {
    if (ref.num >= file.next && !seen.has(ref.num) && changed.has(ref.num)) {
      seen.add(ref.num);
      queue.push(ref.num);
    }
  });
  for (const [id, value] of changed) {
    if (id === TRAILER) {
      see(value);
      continue;
    }
    if (id >= file.next || same(value, file.get(id))) continue;
    out.push([id, value]);
    see(value);
  }
  while (queue.length) {
    const id = queue.pop()!;
    const value = changed.get(id)!;
    out.push([id, value]);
    see(value);
  }
  return out;
}

const same = (a: Obj, b: Obj): boolean =>
  a === b || (a instanceof Stream || b instanceof Stream ? a instanceof Stream && b instanceof Stream && a.data === b.data && source(a.dict) === source(b.dict) : source(a, undefined, false) === source(b, undefined, false));

/** The file with the changes after it. No change = the very bytes that were opened. */
function buildFile(view: View, onYield?: () => void): Buffer {
  const { file } = view;
  const objects = changedObjects(view);
  if (!objects.length) return file.buf;
  const written = objects.map(([id, value]): [number, number, Buffer] => {
    onYield?.();
    return [id, file.gen(id), objectBytes(value)];
  });
  const last = file.buf[file.buf.length - 1];
  const gap = last === 10 || last === 13 ? Buffer.alloc(0) : latin1('\n');
  const trailer: Record<string, Obj | undefined> = {};
  for (const [key, value] of file.trailer.map) {
    if (!['Size', 'Prev', 'XRefStm', 'Type', 'W', 'Index', 'Length', 'Filter', 'DecodeParms', 'DL', 'F', 'FFilter', 'FDecodeParms'].includes(key)) trailer[key] = value;
  }
  const info = view.info();
  if (info !== null) trailer.Info = info;
  trailer.Prev = file.startXref;
  const id = file.trailer.raw('ID');
  if (Array.isArray(id) && id.length === 2) {
    const hash = createHash('sha256');
    for (const [, , body] of written) hash.update(body);
    trailer.ID = [id[0], new Str(hash.digest().toString('latin1', 0, 16))];
  }
  const at = file.buf.length + gap.length - file.start;
  if (at > 0xffffffff || (!file.usesStream && at > 9_999_999_999)) throw new Error('the file is too large');
  const next = Math.max(file.next, file.highest + 1, ...[objects.reduce((max, [num_]) => Math.max(max, num_), 0) + 1]);
  return Buffer.concat([file.buf, gap, writeObjects(written, at, trailer, file.usesStream, next)]);
}

class Snapshot implements EngineSnapshot {
  constructor(private readonly view: View) {}

  async build(o: EngineRunOptions): Promise<EngineBuild> {
    return { bytes: plainBytes(buildFile(this.view, () => o.onYield())), incremental: true };
  }

  async verify(bytes: Uint8Array, o: EngineRunOptions): Promise<void> {
    checkBuilt(this.view, bytes, () => o.onYield());
  }
}

function checkBuilt(view: View, bytes: Uint8Array, onYield?: () => void): void {
  const fail = (what: string): never => {
    throw new Error(`the new PDF is not right: ${what}`);
  };
  const { file } = view;
  if (bytes.length < file.buf.length || file.buf.compare(bytes, 0, file.buf.length) !== 0) fail('its old content changed');
  const after = openView(bytes); // strict, with nothing taken from the open document
  onYield?.();
  const written = new Map(changedObjects(view));
  for (const [id, value] of written) {
    onYield?.();
    const now = after.object(id);
    const equal = value instanceof Stream && now instanceof Stream ? Buffer.compare(value.data, now.data) === 0 && source(value.dict, undefined, false) === source(now.dict, undefined, false) : source(value, undefined, false) === source(now, undefined, false);
    if (!equal) fail(`object ${id}`);
  }
  for (const [id, entry] of file.entries) {
    const now = after.file.entries.get(id);
    if (!written.has(id) && (!now || now.at !== entry.at || now.gen !== entry.gen || now.packed !== entry.packed)) fail(`object ${id} moved`);
  }
  if (JSON.stringify(pageInfos(after)) !== JSON.stringify(pageInfos(view))) fail('its pages');
  onYield?.();
  if (JSON.stringify(readContents(after)) !== JSON.stringify(readContents(view))) fail('its comments or form');
  if (JSON.stringify(bookmarkModel(after)) !== JSON.stringify(bookmarkModel(view))) fail('its bookmarks');
  if (JSON.stringify(propertyModel(after)) !== JSON.stringify(propertyModel(view))) fail('its properties');
}

// ===== ENGINE =====

interface StepData {
  before: Map<number, Obj | undefined>;
  after: Map<number, Obj>;
  touched: number[];
  pagesChanged: boolean;
  bookmarksChanged: boolean;
  propertiesChanged: boolean;
}

function userName(): string {
  try {
    return userInfo().username.slice(0, LIMIT.author);
  } catch {
    return ''; // (a system without a name for the user)
  }
}

class PdfEngine implements EditEngine<PdfOp, PdfChange> {
  readonly ops = PDF_OPS;
  private readonly objects = new Map<number, Obj>();
  private next: number;
  private readonly file: PdfFile;
  private id: string | undefined;
  /** The state now; a change needs a new one. */
  private now: View | undefined;

  constructor(base: View) {
    this.file = base.file;
    this.next = base.file.next;
    bookmarkModel(base); // (a broken reference in them must be known before new objects get their numbers)
  }

  parse(raw: Record<string, unknown>): PdfOp {
    return parseOp(raw);
  }

  apply(op: PdfOp): EngineStep<PdfChange> | null {
    this.now = undefined;
    const change = new Change(this.file, this.objects, this.next);
    try {
      runOp(change, op);
      if (!change.before.size || !(change.touched.size || change.pagesChanged || change.bookmarksChanged || change.propertiesChanged)) {
        restore(this.objects, change.before);
        return null;
      }
      const after = new Map([...change.before.keys()].map((id) => [id, this.objects.get(id)!]));
      const data: StepData = { before: change.before, after, touched: [...change.touched], pagesChanged: change.pagesChanged, bookmarksChanged: change.bookmarksChanged, propertiesChanged: change.propertiesChanged };
      const step = { label: LABELS[op.kind], change: this.change(data), undo: data };
      this.next = change.next; // numbers are not used twice, also not after an undo
      return step;
    } catch (err) {
      restore(this.objects, change.before);
      this.now = undefined;
      throw err;
    }
  }

  undo(step: EngineStep<PdfChange>): PdfChange {
    this.now = undefined;
    const data = step.undo as StepData;
    restore(this.objects, data.before);
    return this.change(data);
  }

  redo(step: EngineStep<PdfChange>): PdfChange {
    this.now = undefined;
    const data = step.undo as StepData;
    restore(this.objects, data.after);
    return this.change(data);
  }

  private view(): View {
    return (this.now ??= new View(this.file, this.objects));
  }

  private change({ touched, pagesChanged, bookmarksChanged, propertiesChanged }: StepData): PdfChange {
    const view = this.view();
    return { ...(pagesChanged ? { pages: pageInfos(view) } : {}), ...(pagesChanged || bookmarksChanged ? { bookmarks: bookmarkModel(view).bookmarks } : {}), ...(propertiesChanged ? { properties: readProperties(view) } : {}), contents: readContents(view, new Set(touched)) };
  }

  model(): PdfEditModel {
    const view = this.view();
    const xfa = xfaReason(view);
    const sums = calculated(view);
    this.id ??= createHash('sha256').update(this.file.buf).digest('hex');
    return { file: { size: this.file.buf.length, id: this.id }, pages: pageInfos(view), contents: readContents(view), ...bookmarkModel(view), ...propertyModel(view), author: userName(), ...(sums.length ? { calculated: sums } : {}), ...(xfa ? { formLocked: xfa, pagesLocked: xfa } : {}) };
  }

  /**
   * `file`: the part after the old bytes (`tail`), so that the page can show the edited state: its own bytes up to `base`, then
   * the tail. `base`: all the old bytes, for a page that has others. `extract`: a new PDF with only the given pages.
   */
  read(query: Record<string, unknown>): { base: number; tail: Uint8Array } | { data: Uint8Array } {
    if (query.kind === 'file') {
      const bytes = buildFile(this.view());
      return { base: this.file.buf.length, tail: new Uint8Array(bytes.subarray(this.file.buf.length)) };
    }
    if (query.kind === 'base') return { data: new Uint8Array(this.file.buf) };
    if (query.kind === 'extract') return { data: extractPages(this.view(), idList(query.pages)) };
    return invalid();
  }

  snapshot(): EngineSnapshot {
    return new Snapshot(new View(this.file, new Map(this.objects)));
  }
}

function restore(objects: Map<number, Obj>, values: ReadonlyMap<number, Obj | undefined>): void {
  for (const [id, value] of values) {
    if (value === undefined) objects.delete(id);
    else objects.set(id, value);
  }
}

/** Opens a PDF for editing. Throws EngineRefusal with the reason for a file that stays view-only. */
export async function openPdfEngine(base: Uint8Array, context: EngineContext): Promise<EditEngine<PdfOp, PdfChange>> {
  try {
    return new PdfEngine(openView(base));
  } catch (err) {
    if (err instanceof Damaged) context.log('info', `[pdf] ${context.fileName} is view-only: ${err.detail}`);
    throw err;
  }
}
