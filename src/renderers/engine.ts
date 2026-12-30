// The contract between the host (EngineDocument in src/viewerProvider.ts) and the edit engines of Word, PowerPoint and PDF
// files (0.2.5). Pure module (no `vscode` import). The host owns the queue, versions, undo steps, save, backup and every
// question to the user; an engine only changes its own model and turns it into bytes.

import { parseZip, readEntry, type ZipEntry, type ZipPackage } from './sheet';

// ===== TYPES =====

export type EngineFormat = 'docx' | 'pptx' | 'pdf';

/** One user action that was applied (= one undo step). The host keeps it and gives the same object back to undo / redo. */
export interface EngineStep<Change = unknown> {
  /** Shown by VS Code: "Undo <label>". */
  label: string;
  /** What the webviews need to follow this action. Structured-clone data; Uint8Array is allowed, a Node Buffer is not. */
  change: Change;
  /** Private data of the engine (what undo and redo need). The host never looks at it and never sends it. */
  undo: unknown;
}

/** The new file, and what the engine changed in it: the host compares everything else with the old file byte for byte. */
export type EngineBuild =
  | { bytes: Uint8Array; parts: { changed: readonly string[]; added: readonly string[]; removed: readonly string[] } }
  /** PDF. `incremental`: the old file is the unchanged start of the new one. */
  | { bytes: Uint8Array; incremental: boolean };

export interface EngineRunOptions {
  purpose: 'save' | 'backup';
  /** Call it in long loops: it throws when the user cancelled (let it pass through). */
  onYield(): void;
}

/** The state at one moment. Later edits must not change it: the host builds from it while the user types on. */
export interface EngineSnapshot {
  build(o: EngineRunOptions): Promise<EngineBuild>;
  /** Opens `bytes` again and compares it with this state (text, parts, relations). Throws when anything differs. */
  verify(bytes: Uint8Array, o: EngineRunOptions): Promise<void>;
}

/**
 * An open file that can be edited. The host calls one method at a time (its queue) and waits for the result. `apply` is all or
 * nothing: when it throws, the model is as it was before.
 */
export interface EditEngine<Op = unknown, Change = unknown> {
  /** The `kind`s of the ops it takes (the webview shows only these actions). */
  readonly ops: readonly string[];
  /** Checks one op from the webview: every field, type, size and range. Throws EngineRefusal('invalid'). Returns only known fields. */
  parse(raw: Record<string, unknown>): Op;
  /** null = the op changes nothing (no undo step, the file stays clean). Throws EngineRefusal to refuse it. */
  apply(op: Op): EngineStep<Change> | null | Promise<EngineStep<Change> | null>;
  /** True for an op that carries what it was made on: `apply` moves it to the state of now, so a change of another panel does not make it stale. */
  rebases?(op: Op): boolean;
  /** Return the change for the webviews. A throw means the model is broken: the host stops all further edits. */
  undo(step: EngineStep<Change>): Change | Promise<Change>;
  redo(step: EngineStep<Change>): Change | Promise<Change>;
  /** The whole state for a webview that starts to edit or lost track. Structured-clone data. */
  model(): unknown | Promise<unknown>;
  /** Questions that change nothing (find, a page of a long model, word count). `query` is checked like an op (shape only). */
  read?(query: Record<string, unknown>): unknown | Promise<unknown>;
  /** Synchronous and cheap: called for every save and hot-exit backup. */
  snapshot(): EngineSnapshot;
  dispose?(): void;
}

export interface EngineContext {
  fileName: string;
  log(level: 'info' | 'warn', message: string): void;
}

/** Opens `base` for editing. Throws EngineRefusal('blocked') with the reason for a file that must stay view-only. Keeps `base` as it is. */
export type EngineLoader = (base: Uint8Array, context: EngineContext) => Promise<EditEngine>;

/** A refusal with a text for the user. Any other error counts as a bug ("Internal check failed. Nothing was changed."). */
export class EngineRefusal extends Error {
  constructor(
    readonly code: 'invalid' | 'blocked',
    message: string,
  ) {
    super(message);
    this.name = 'EngineRefusal';
  }
}

/** Also true for an engine from another bundle (tests), where `instanceof` is not. */
export function isEngineRefusal(err: unknown): err is EngineRefusal {
  return err instanceof Error && err.name === 'EngineRefusal';
}

// ===== OP SHAPE (before the engine sees it) =====

export const ENGINE_LIMITS = {
  /** All text of one op together (UTF-16 units). */
  chars: 4 * 1024 * 1024,
  /** All Uint8Array bytes of one op together (a picture). */
  bytes: 32 * 1024 * 1024,
  /** Objects, arrays and values of one op together. */
  nodes: 200_000,
  depth: 16,
} as const;

const LONE_SURROGATE_RE = /[\uD800-\uDBFF](?![\uDC00-\uDFFF])|(?<![\uD800-\uDBFF])[\uDC00-\uDFFF]/;

/**
 * A copy of `raw` made only of plain objects, arrays, strings, finite numbers, booleans, null and Uint8Array, inside
 * ENGINE_LIMITS; or the reason (user text) why it is refused. The engine then checks the meaning (EditEngine.parse).
 */
export function engineOpShape(raw: unknown): { ok: true; op: Record<string, unknown> } | { ok: false; reason: string } {
  const bad = 'FileStudio could not read this change. Nothing was changed.';
  let chars = 0;
  let bytes = 0;
  let nodes = 0;
  const refuse = (reason: string): never => {
    throw new EngineRefusal('invalid', reason);
  };
  const text = (value: string): string => {
    chars += value.length;
    if (chars > ENGINE_LIMITS.chars) refuse('This change is too large (max 4 million characters).');
    if (LONE_SURROGATE_RE.test(value)) refuse('The text has an unpaired surrogate character and cannot be saved.');
    return value;
  };
  const copy = (value: unknown, depth: number): unknown => {
    if (++nodes > ENGINE_LIMITS.nodes || depth > ENGINE_LIMITS.depth) refuse('This change is too large.');
    if (value === null || typeof value === 'boolean') return value;
    if (typeof value === 'string') return text(value);
    if (typeof value === 'number') return Number.isFinite(value) ? value : refuse(bad);
    if (value instanceof Uint8Array) {
      bytes += value.byteLength;
      if (bytes > ENGINE_LIMITS.bytes) refuse('This change is too large (max 32 MB of pictures).');
      return new Uint8Array(value); // a copy: the message buffer may be shared
    }
    if (Array.isArray(value)) return Array.from(value, (item) => copy(item, depth + 1)); // (visits holes: undefined is refused)
    if (typeof value !== 'object') return refuse(bad);
    const proto: unknown = Object.getPrototypeOf(value);
    if (proto !== null && Object.prototype.toString.call(value) !== '[object Object]') return refuse(bad);
    const out: Record<string, unknown> = {};
    for (const [key, item] of Object.entries(value as object)) {
      if (item === undefined) continue; // an optional field that is not set
      if (key === '__proto__') refuse(bad);
      out[text(key)] = copy(item, depth + 1);
    }
    return out;
  };
  try {
    if (typeof raw !== 'object' || raw === null || Array.isArray(raw) || raw instanceof Uint8Array) return { ok: false, reason: bad };
    const op = copy(raw, 0) as Record<string, unknown>;
    return typeof op.kind === 'string' && op.kind.length > 0 && op.kind.length <= 64 ? { ok: true, op } : { ok: false, reason: bad };
  } catch (err) {
    return { ok: false, reason: isEngineRefusal(err) ? err.message : bad };
  }
}

// ===== CHECK OF A BUILT FILE (independent of the engine) =====

/** The stored bytes of an entry: local header, data and data descriptor. */
function rawEntry(zip: ZipPackage, entry: ZipEntry): Buffer {
  return zip.buf.subarray(entry.lho, entry.spanEnd);
}

/**
 * The host's own check of a build, before the engine's `verify`: a Word / PowerPoint package has exactly the parts it should have,
 * every part the engine did not name is the same stored bytes, and the named ones can be unpacked (CRC). A PDF that
 * says `incremental` starts with all the bytes of the old file. Throws on any difference.
 */
export async function checkEngineBuild(format: EngineFormat, base: Uint8Array, built: EngineBuild, onYield?: () => void): Promise<void> {
  const { bytes } = built;
  if (format === 'pdf') {
    if (!('incremental' in built)) throw new Error('the PDF build does not say how it was made');
    if (Buffer.from(bytes.buffer, bytes.byteOffset, Math.min(1024, bytes.length)).indexOf('%PDF-') < 0) throw new Error('the new file is not a PDF');
    if (built.incremental && (bytes.length < base.length || Buffer.compare(bytes.subarray(0, base.length), base) !== 0)) {
      throw new Error('the original content of the PDF would change');
    }
    return;
  }
  if (!('parts' in built)) throw new Error('the build does not list its parts');
  const key = (name: string): string => name.toLowerCase(); // part names are case-insensitive
  const before = parseZip(base);
  const after = parseZip(bytes);
  const changed = new Set(built.parts.changed.map(key));
  const added = new Set(built.parts.added.map(key));
  const removed = new Set(built.parts.removed.map(key));
  for (const entry of before.entries) {
    const now = after.get(entry.name);
    if (removed.has(key(entry.name))) {
      if (now) throw new Error(`the part ${entry.name} should be gone`);
      continue;
    }
    if (!now) throw new Error(`the part ${entry.name} is missing`);
    if (!changed.has(key(entry.name)) && Buffer.compare(rawEntry(before, entry), rawEntry(after, now)) !== 0) {
      throw new Error(`the part ${entry.name} changed, but no edit belongs to it`);
    }
  }
  for (const entry of after.entries) {
    const old = before.get(entry.name);
    if (!old && !added.has(key(entry.name))) throw new Error(`the part ${entry.name} was added, but no edit belongs to it`);
    if (!old || changed.has(key(entry.name))) await readEntry(after, entry, onYield); // size and CRC
  }
}
