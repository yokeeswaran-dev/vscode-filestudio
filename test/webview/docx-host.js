// A mock host for the Word editor (0.2.5): it answers like EngineEditorProvider in src/viewerProvider.ts, with the real engine of
// docx.ts (edits in order, versions, undo / redo, the stale rule, a fresh model after a refused edit).
'use strict';
const H = require('./harness');

/** @param {string} fileName @param {() => Buffer | Promise<Buffer>} build @param {{ editState?: object, slow?: number }} [opts] slow: ms until an answer */
function docxEditHost(fileName, build, opts = {}) {
  const D = H.renderer('docx');
  const host = {
    kind: 'docx',
    fileName,
    log: [],
    ops: [],
    refused: [],
    commands: [],
    flushed: [],
    links: [],
    reads: [],
    drafts: 0,
    version: 0,
    minBase: 0,
    modelAt: 0,
    editing: false,
    done: [],
    undone: [],
    engine: undefined,
    editState: opts.editState ?? { editable: true, kinds: ['docxEdit'] },
    slow: opts.slow ?? 0,
  };
  const model = () => {
    host.editing = true;
    host.minBase = host.modelAt = host.version;
    return { type: 'editModel', version: host.version, model: host.engine.model(), ops: host.engine.ops };
  };
  const step = (direction) => {
    const from = direction === 'undo' ? host.done : host.undone;
    const entry = from.pop();
    if (!entry) return [];
    const change = host.engine[direction](entry);
    (direction === 'undo' ? host.undone : host.done).push(entry);
    host.version++;
    host.minBase = host.version;
    return [{ type: 'engineChange', version: host.version, change, origin: direction }];
  };
  /** Another panel of the same file makes an edit: the message for this page. */
  host.other = async (op) => {
    const made = await host.engine.apply(host.engine.parse(op));
    host.done.push(made);
    host.version++;
    host.minBase = host.version;
    return { type: 'engineChange', version: host.version, change: made.change, origin: 'edit' };
  };
  /** The document as it is now, built and verified like a save. */
  host.build = async () => {
    const run = { purpose: 'save', onYield() {} };
    const s = host.engine.snapshot();
    const built = await s.build(run);
    await s.verify(built.bytes, run);
    return Buffer.from(built.bytes);
  };
  host.receive = async (msg) => {
    if (host.slow) await H.sleep(host.slow);
    switch (msg.type) {
      case 'log':
        host.log.push(msg);
        return [];
      case 'ready': {
        host.editing = false;
        host.bytes ??= new Uint8Array(await build());
        return [await host.init()];
      }
      case 'startEdit':
        try {
          host.engine ??= await D.openDocxEngine(host.bytes);
          if (host.editing) host.version++;
        } catch (err) {
          return [{ type: 'editModel', version: host.version, error: { code: 'blocked', reason: err.message } }];
        }
        return [model()];
      case 'stopEdit':
        host.editing = false;
        return host.done.length ? [await host.init()] : [];
      case 'edit': {
        const refuse = (code, reason) => {
          host.refused.push(reason);
          const out = [{ type: 'editResult', editId: msg.editId, accepted: false, code, reason }];
          if (msg.baseVersion >= host.modelAt) {
            host.version++;
            out.push(model());
          }
          return out;
        };
        if (msg.baseVersion < host.minBase) return refuse('stale', 'The document was changed in another place.');
        const { op } = msg.intent;
        try {
          const made = await host.engine.apply(host.engine.parse(op));
          host.ops.push(op);
          if (made) {
            host.done.push(made);
            host.undone = [];
            host.version++;
          }
          return [{ type: 'editResult', editId: msg.editId, accepted: true, version: host.version, ...(made ? { change: made.change } : {}) }];
        } catch (err) {
          return refuse(err.code ?? 'internal', err.message);
        }
      }
      case 'engineRead':
        host.reads.push(msg.query.kind);
        try {
          return [{ type: 'engineReadResult', reqId: msg.reqId, version: host.version, result: await host.engine.read(msg.query) }];
        } catch (err) {
          return [{ type: 'engineReadResult', reqId: msg.reqId, version: host.version, error: err.message }];
        }
      case 'command':
        host.commands.push(msg.id);
        return msg.id === 'save' ? [] : step(msg.id);
      case 'flushed':
        host.flushed.push(msg.id);
        return [];
      case 'draftTyped':
        host.drafts++;
        return [];
      case 'openLink':
        host.links.push(msg.href);
        return [];
      default:
        return [];
    }
  };
  host.init = async () => {
    const bytes = host.done.length ? await host.build() : host.bytes;
    const res = await D.renderDocx(new Uint8Array(bytes));
    return { type: 'init', kind: 'docx', fileName, html: res.html, warnings: res.warnings, editState: host.editState };
  };
  return host;
}

module.exports = { docxEditHost };
