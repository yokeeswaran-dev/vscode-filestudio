// The PowerPoint editor in the harness, on the REAL host: every message of the page goes to PptxViewerProvider in
// src/viewerProvider.ts (through test/host/fake-vscode.js) with the real engine of pptx.ts, and every answer back to the page.
// VS Code's part (undo, redo, save) is played here: `undo()`, `redo()`, `save()`; the page's commands do the same.
'use strict';
const fs = require('node:fs');
const { T, vscode, host: real, extensionUri, token, writeTmp, waitFor } = require('../host/load-host');

const ANSWERS = {
  ready: (msg, m) => m.type === 'init' || m.type === 'error',
  startEdit: (msg, m) => m.type === 'editModel',
  edit: (msg, m) => m.type === 'editResult' && m.editId === msg.editId,
  pickSlides: (msg, m) => m.type === 'slideSource',
  engineRead: (msg, m) => m.type === 'engineReadResult' && m.reqId === msg.reqId,
  getSlide: (msg, m) => (m.type === 'slide' || m.type === 'slideError') && m.reqId === msg.reqId,
};

// The harness carries JSON only: pictures (Uint8Array) go through it as base64.
const pack = (v) => (v instanceof Uint8Array ? { $bytes: Buffer.from(v).toString('base64') } : Array.isArray(v) ? v.map(pack) : v && typeof v === 'object' ? Object.fromEntries(Object.entries(v).map(([k, x]) => [k, pack(x)])) : v);
const unpack = (v) => (v && typeof v === 'object' && !(v instanceof Uint8Array) ? (typeof v.$bytes === 'string' ? new Uint8Array(Buffer.from(v.$bytes, 'base64')) : Array.isArray(v) ? v.map(unpack) : Object.fromEntries(Object.entries(v).map(([k, x]) => [k, unpack(x)]))) : v);

let counter = 0;

/** @param {string} fileName @param {Buffer} bytes @param {{ slow?: number }} [opts] slow: ms until an answer of the host reaches the page */
async function pptxEditHost(fileName, bytes, opts = {}) {
  const uri = writeTmp(`wv-pptx${++counter}/${fileName}`, bytes);
  const provider = new real.PptxViewerProvider(extensionUri, vscode.Uri.file(uri.fsPath + '-storage'));
  const doc = provider.openCustomDocument(uri, {}, token);
  const done = [];
  const undone = [];
  provider.onDidChangeCustomDocument((e) => {
    if (!e.undo) return;
    done.push(e);
    undone.length = 0;
  });
  const panel = T.createPanel();
  panel.active = true;
  /** Messages the page did not get yet. */
  let queue = [];
  let answering = 0;
  let pumping = Promise.resolve();
  const pump = () => {
    pumping = pumping.then(async () => {
      if (answering || !queue.length || !host.page || host.page.isClosed()) return;
      const list = queue.splice(0);
      await host.page.evaluate((msgs) => window.__fsDeliver(msgs), pack(list)).catch(() => undefined);
    });
  };
  panel.webview.postMessage = async (msg) => {
    const copy = structuredClone(msg);
    panel.posted.push(copy);
    queue.push(copy);
    setImmediate(pump);
    return true;
  };
  provider.resolveCustomEditor(doc, panel, token);

  const host = {
    kind: 'pptx',
    provider,
    fileName,
    doc,
    uri,
    panel,
    log: [],
    /** Every message of the page (without 'log'). */
    got: [],
    done,
    undone,
    saves: 0,
    slow: opts.slow ?? 0,
    page: undefined,
    /** For `opts.before` of the harness. */
    before: async (page) => {
      host.page = page;
      await page.evaluateOnNewDocument(() => {
        Uint8Array.prototype.toJSON = function () {
          let s = '';
          for (let i = 0; i < this.length; i += 8192) s += String.fromCharCode(...this.subarray(i, i + 8192));
          return { $bytes: btoa(s) };
        };
        const unpack = (v) => {
          if (!v || typeof v !== 'object' || v instanceof Uint8Array) return v;
          if (typeof v.$bytes === 'string') return Uint8Array.from(atob(v.$bytes), (c) => c.charCodeAt(0));
          for (const key of Object.keys(v)) v[key] = unpack(v[key]);
          return v;
        };
        window.addEventListener('message', (e) => unpack(e.data), true);
      });
    },
    async receive(raw) {
      const msg = unpack(raw);
      if (msg.type === 'log') {
        host.log.push(msg);
        return [];
      }
      host.got.push(msg);
      if (msg.type === 'command') {
        if (msg.id === 'save') await host.save();
        else await host[msg.id]();
        return pack(queue.splice(0));
      }
      const from = panel.posted.length;
      const answer = ANSWERS[msg.type];
      answering++;
      try {
        panel.send(msg);
        if (answer) await waitFor(() => panel.posted.slice(from).find((m) => answer(msg, m)), 30000, `the answer to ${msg.type}`);
        if (host.slow) await new Promise((r) => setTimeout(r, host.slow));
      } finally {
        answering--;
      }
      setImmediate(pump);
      return pack(queue.splice(0));
    },
    /** The edits the page sent (without `was`, the text they were made on). */
    ops: () => host.got.filter((m) => m.type === 'edit').map(({ intent: { op: { was, ...op } } }) => op),
    /** An edit of another panel: in the document's queue, told to this page. `first`: what the queue waits for before it. */
    other: (op, first) => {
      const view = [...doc.views][0];
      return doc.queue.run(async () => {
        await first?.();
        const step = await doc.engine.apply(doc.engine.parse(op));
        doc.commit(step);
        view.minBase = doc.version;
        view.session.post({ type: 'engineChange', version: doc.version, change: step.change, origin: 'edit' });
      });
    },
    /** The reasons of refused edits. */
    refused: () => panel.posted.filter((m) => m.type === 'editResult' && !m.accepted).map((m) => m.reason),
    undo: async () => {
      const e = done.pop();
      if (!e) return;
      undone.push(e);
      await e.undo();
    },
    redo: async () => {
      const e = undone.pop();
      if (!e) return;
      done.push(e);
      await e.redo();
    },
    save: async () => {
      // VS Code waits for the save; the page may still send what was typed (flushRequest), so the answers must flow.
      host.saves++;
      host.saved = provider.saveCustomDocument(doc, token);
      return undefined;
    },
    /** Saves and gives the bytes on the disk. */
    file: async () => {
      await provider.saveCustomDocument(doc, token);
      return fs.readFileSync(uri.fsPath);
    },
    dispose: () => {
      panel.dispose();
      doc.dispose();
    },
  };
  return host;
}

module.exports = { pptxEditHost };
