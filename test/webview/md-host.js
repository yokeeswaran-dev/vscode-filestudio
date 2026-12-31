// A mock Markdown host with the editing messages of v0.2.0 (P6) for the webview tests: it answers like MarkdownView in
// src/viewerProvider.ts (init / markdownUpdate with blocks, limits and edit state, setMode, edit with the real
// applyMdTextEdits + verifyMdEdit, command undo / redo with a small undo stack, flushed, editAnyway). (0.2.4) Text edit: only the source
// goes to the page, and a raw edit is answered without an update.
'use strict';
const H = require('./harness');

/**
 * A Markdown host with the editing messages. `opts`: editState, limits (what init says), mode (the host's default mode),
 * eol. The host keeps `commands`, `edits` (accepted), `refused`, `flushed`, `anyway`.
 */
function mdHost(fileName, text, opts = {}) {
  const M = H.renderer('markdown');
  const host = H.markdownHost(fileName, text);
  Object.assign(host, {
    origin: '',
    mode: opts.mode || 'preview',
    editState: opts.editState || { editable: true, kinds: ['mdText'] },
    limits: opts.limits || { wysiwyg: true },
    eol: opts.eol || (text.includes('\r\n') ? '\r\n' : '\n'),
    commands: [],
    edits: [],
    refused: [],
    flushed: [],
    anyway: 0,
    tools: [],
    pictures: [],
    undoStack: [],
    redoStack: [],
    modes: [],
    lines: [],
    inits: 0,
  });
  const wysiwygOn = () => host.mode === 'wysiwyg' && host.editState.editable && host.limits.wysiwyg && (host.editState.kinds?.includes('mdText') || host.editState.code === 'fidelity');
  const textOn = () => host.limits.text !== false && (host.editState.editable || host.editState.code === 'readOnly');
  host.payload = () => {
    if (host.mode === 'wysiwyg' && !wysiwygOn()) host.mode = 'preview';
    if (host.mode === 'text' && !textOn()) host.mode = 'preview';
    const res = host.mode !== 'preview' ? { html: '', toc: M.markdownHeadings(host.text) } : host.render();
    return {
      ...(host.mode === 'text' ? { mode: 'text' } : {}),
      html: res.html,
      toc: res.toc,
      source: host.text,
      version: host.version,
      eol: host.eol,
      limits: host.limits,
      resourceBase: `${host.origin || ''}/res/`,
      readOnly: !host.editState.editable,
      editState: host.editState,
      // (0.2.2) opts.preview: lineHeight, doubleClickToTextEdit (the settings the host reads)
      ...(opts.preview ? { preview: opts.preview } : {}),
      ...(host.mode === 'wysiwyg' ? { blocks: M.markdownBlocks(host.text, { contextCheck: true }) } : {}),
    };
  };
  host.update = () => ({ type: 'markdownUpdate', ...host.payload() });
  const base = host.receive.bind(host);
  host.receive = async (msg) => {
    switch (msg.type) {
      case 'ready': {
        // (0.2.2) opts.startLine / opts.returnMode: the init of the way back from Text edit (first init only, like the host)
        const back = host.inits++ === 0 ? { ...(opts.startLine === undefined ? {} : { startLine: opts.startLine }), ...(opts.returnMode ? { returnMode: opts.returnMode } : {}) } : {};
        return [{ type: 'init', kind: 'markdown', fileName, mode: host.mode, ...host.payload(), ...back, ...host.reload }];
      }
      case 'reloadPage': // the real host loads the page again; the test does it with view.reload()
        host.reload = { startLine: msg.line, returnMode: msg.mode ?? 'wysiwyg', reloaded: true };
        host.mode = msg.mode ?? 'wysiwyg';
        return [];
      case 'setMode':
        host.modes.push(msg.mode);
        host.lines.push(msg.line);
        // The real host reopens the tab as a text editor: no rendering follows.
        if (msg.mode === 'vscode' || (msg.mode === 'text' && !textOn())) return [];
        host.mode = msg.mode;
        return [host.update()];
      case 'editAnyway':
        host.anyway++;
        return [];
      case 'flushed':
        host.flushed.push(msg.ok === false ? `${msg.id} not ok` : msg.id);
        return [];
      case 'command': {
        host.commands.push(msg.id);
        if (msg.id === 'undo' && host.undoStack.length) {
          host.redoStack.push(host.text);
          host.text = host.undoStack.pop();
          host.version++;
          return [host.update()];
        }
        if (msg.id === 'redo' && host.redoStack.length) {
          host.undoStack.push(host.text);
          host.text = host.redoStack.pop();
          host.version++;
          return [host.update()];
        }
        return [];
      }
      case 'mdTool': {
        // (0.2.5) the real planner; like the host: the update first, then the answer
        const plan = msg.op === 'footnote' ? M.planMdFootnote(host.text, msg.line, msg.ch, host.eol) : (msg.op === 'toc' ? M.planMdToc : M.planMdTidyTable)(host.text, msg.line, host.eol);
        host.tools.push([msg.op, msg.line]);
        if (plan.reason || !plan.edits.length) return [{ type: 'mdToolResult', text: plan.reason ?? plan.done }];
        host.undoStack.push(host.text);
        host.redoStack.length = 0;
        host.text = M.applyMdTextEdits(host.text, plan.edits);
        host.version++;
        return [host.update(), { type: 'mdToolResult', text: plan.done }];
      }
      case 'addPicture':
        host.pictures.push(msg);
        return [{ type: 'mdPicture', ...opts.picture }];
      case 'edit': {
        const reject = (code, reason) => {
          host.refused.push({ code, reason, editId: msg.editId });
          return [{ type: 'editResult', editId: msg.editId, accepted: false, code, reason, version: host.version }, host.update()];
        };
        if (msg.baseVersion !== host.version) return reject('stale', 'The file changed while you were editing. Your change was not applied; the view was refreshed.');
        const edits = msg.intent.edits;
        for (const e of edits) if (host.text.slice(e.start, e.end) !== e.oldText) return reject('invalid', 'FileStudio could not read this change. Nothing was changed.');
        const fixed = edits.map((e) => ({ ...e, text: e.text.replace(/\r\n|\r|\n/g, host.eol) }));
        let next;
        try {
          next = M.applyMdTextEdits(host.text, fixed);
        } catch {
          return reject('invalid', 'FileStudio could not read this change. Nothing was changed.');
        }
        const { raw, blocks } = msg.intent;
        if (!raw && !M.verifyMdEdit(host.text, fixed, next, blocks).ok) return reject('blocked', blocks ? 'It cannot go there: in the file it would become a part of the text beside it. Nothing was moved.' : 'This change would also change other parts of the file; it was not applied.');
        host.undoStack.push(host.text);
        host.redoStack.length = 0;
        host.edits.push(fixed);
        host.text = next;
        host.version++;
        const result = { type: 'editResult', editId: msg.editId, accepted: true, version: host.version };
        return msg.intent.raw && host.mode === 'text' ? [result] : [result, host.update()];
      }
      default:
        return base(msg);
    }
  };
  return host;
}

module.exports = { mdHost };
