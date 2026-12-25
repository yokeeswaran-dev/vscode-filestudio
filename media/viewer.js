// @ts-check
/*
 * FileStudio — webview script, bundled by esbuild into dist/viewer.js (ESM, code splitting).
 *
 * One script serves every view kind. <body data-kind> says which view is loading and the extension's
 * `init` message carries the data:
 *   sheet / csv  → virtual spreadsheet grid  (GRID, SHEET TABS, FORMULA BAR, STATUS BAR)
 *   markdown     → GitHub-like preview        (MARKDOWN)
 *   docx         → page-like document view    (DOCX)
 *   pdf          → pdf.js page viewer         (PDF)
 *   pptx         → presentation view          (PPTX)
 *
 * Plain browser JS with JSDoc types. The message protocol and the grid model are the TypeScript
 * interfaces in src/viewerProvider.ts and src/renderers/sheet.ts (type-only imports below).
 */

// @ts-ignore -- side-effect CSS import: esbuild emits it as dist/viewer.css (KaTeX styles for the Markdown view).
import 'katex/dist/katex.min.css';
// (v0.2.0, P6) The WYSIWYG editor's styles (Milkdown Crepe theme, only the parts of the features used; every rule is scoped
// to .milkdown). Static, like KaTeX: esbuild adds them to dist/viewer.css; the editor code itself loads lazily.
// @ts-ignore -- side-effect CSS import
import '@milkdown/crepe/theme/common/prosemirror.css';
// @ts-ignore -- side-effect CSS import
import '@milkdown/crepe/theme/common/reset.css';
// @ts-ignore -- side-effect CSS import
import '@milkdown/crepe/theme/common/block-edit.css';
// @ts-ignore -- side-effect CSS import
import '@milkdown/crepe/theme/common/cursor.css';
// @ts-ignore -- side-effect CSS import
import '@milkdown/crepe/theme/common/link-tooltip.css';
// @ts-ignore -- side-effect CSS import
import '@milkdown/crepe/theme/common/list-item.css';
// @ts-ignore -- side-effect CSS import
import '@milkdown/crepe/theme/common/placeholder.css';
// @ts-ignore -- side-effect CSS import
import '@milkdown/crepe/theme/common/toolbar.css';
// @ts-ignore -- side-effect CSS import
import '@milkdown/crepe/theme/common/table.css';
// @ts-ignore -- side-effect CSS import
import '@milkdown/crepe/theme/frame.css';
// @ts-ignore -- side-effect CSS import: esbuild adds the pdf.js viewer styles (page, text and annotation layers) to dist/viewer.css.
import 'pdfjs-dist/web/pdf_viewer.css';
import { describePdfFailure, missingPdfEngineFeatures, PDF_ENGINE_UNSUPPORTED } from '../src/renderers/pdf';
import DOMPurify from 'dompurify';

/** @typedef {import('../src/renderers/sheet').Range} Range */
/** @typedef {import('../src/renderers/sheet').CellStyle} CellStyle */
/** @typedef {import('../src/renderers/sheet').FontStyle} FontStyle */
/** @typedef {import('../src/renderers/sheet').BorderEdge} BorderEdge */
/** @typedef {import('../src/renderers/sheet').RichRun} RichRun */
/** @typedef {import('../src/renderers/sheet').CellData} CellData */
/** @typedef {import('../src/renderers/sheet').FillLayout} FillLayout */
/** @typedef {import('../src/renderers/sheet').RowData} RowData */
/** @typedef {import('../src/renderers/sheet').SheetMeta} SheetMeta */
/** @typedef {import('../src/renderers/sheet').ColInfo} ColInfo */
/** @typedef {import('../src/renderers/sheet').RowInfo} RowInfo */
/** @typedef {import('../src/renderers/sheet').WorkbookMeta} WorkbookMeta */
/** @typedef {import('../src/renderers/sheet').SelectionStats} SelectionStats */
/** @typedef {import('../src/viewerProvider').HostMessage} HostMessage */
/** @typedef {import('../src/viewerProvider').WebviewMessage} WebviewMessage */
/** @typedef {Extract<HostMessage, { type: 'init', kind: 'sheet' | 'csv' }>} GridInitMessage */
/** @typedef {Extract<HostMessage, { type: 'rows' }>} RowsMessage */
/** @typedef {Extract<HostMessage, { type: 'stats' }>} StatsMessage */
/** @typedef {Extract<HostMessage, { type: 'invalidate' }>} InvalidateMessage */
/** @typedef {{ message: string, detail?: string, canReopenAsText?: boolean }} ErrorInfo */
// (v0.2.0) Editing protocol (contract §2.7), declared once by track F; the editing phases use these names.
/** @typedef {import('../src/renderers/sheet').SheetId} SheetId */
/** @typedef {import('../src/renderers/sheet').CfPaint} CfPaint */
/** @typedef {import('../src/renderers/sheet').EditIntent} EditIntent */
/** @typedef {import('../src/renderers/sheet').EditKind} EditKind */
/** @typedef {import('../src/renderers/sheet').FindQuery} FindQuery */
/** @typedef {import('../src/renderers/sheet').StyleDelta} StyleDelta */
/** @typedef {import('../src/renderers/sheet').BorderSide} BorderSide */
/** @typedef {import('../src/renderers/markdown').MdBlock} MdSourceBlock (the name MdBlock is the preview's rendered block, MARKDOWN) */
/** @typedef {import('../src/renderers/markdown').MdTextEdit} MdTextEdit */
/** @typedef {import('../src/viewerProvider').EditRejectCode} EditRejectCode */
/** @typedef {import('../src/viewerProvider').EditState} EditState */
/** @typedef {import('../src/viewerProvider').RowsPatch} RowsPatch */
/** @typedef {Extract<HostMessage, { type: 'editResult' }>} EditResultMessage */
/** @typedef {Extract<HostMessage, { type: 'patch' }>} PatchMessage */
/** @typedef {Extract<HostMessage, { type: 'editState' }>} EditStateMessage */
/** @typedef {Extract<HostMessage, { type: 'recalcState' }>} RecalcStateMessage */
/** @typedef {Extract<HostMessage, { type: 'findResult' }>} FindResultMessage */
/** @typedef {Extract<HostMessage, { type: 'filterResult' }>} FilterResultMessage */
/** @typedef {Extract<HostMessage, { type: 'columnTexts' }>} ColumnTextsMessage */
/** @typedef {Extract<HostMessage, { type: 'flushRequest' }>} FlushRequestMessage */
/** @typedef {Extract<WebviewMessage, { type: 'edit' }>} EditMessage */

// ===== BOOTSTRAP & MESSAGING =====

/**
 * @typedef {object} VsCodeApi
 * @property {(msg: WebviewMessage) => void} postMessage
 * @property {() => any} getState
 * @property {(state: any) => void} setState
 */

/** VS Code webview API (can only be acquired once per page). */
const vscode = /** @type {VsCodeApi} */ (/** @type {any} */ (globalThis).acquireVsCodeApi());
/** Root container of every view: `<div id="app">` from the extension's HTML. */
const root = /** @type {HTMLElement} */ (document.getElementById('app'));

/** @param {WebviewMessage} msg */
function post(msg) {
  vscode.postMessage(msg);
}

/** View kinds of `init` (HostMessage), i.e. the views this script can show. */
const VIEW_KINDS = ['sheet', 'csv', 'markdown', 'docx', 'pdf', 'pptx'];

/**
 * Routes one extension → webview message to the section that handles it. View-specific messages are only accepted
 * by the view they belong to (`rows` / `stats` / `invalidate`: grid, `markdownUpdate`: markdown preview); a stray one
 * (host bug, late reply) is logged and dropped instead of replacing or corrupting the view on screen.
 * @param {HostMessage} msg
 */
function dispatch(msg) {
  switch (msg.type) {
    case 'init':
      if (!VIEW_KINDS.includes(msg.kind)) {
        logError(`Ignored an 'init' message of unknown kind '${String(msg.kind)}'`);
        showError({ message: `This viewer cannot display content of kind '${String(msg.kind)}'.` });
        break;
      }
      disposeView();
      document.body.dataset.kind = msg.kind;
      if (msg.kind === 'sheet' || msg.kind === 'csv') showGrid(msg);
      else if (msg.kind === 'markdown') showMarkdown(msg);
      else if (msg.kind === 'docx') showDocx(msg);
      else if (msg.kind === 'pdf') showPdf(msg);
      else if (msg.kind === 'pptx') showPptx(msg);
      break;
    case 'rows':
      if (acceptsViewMessage(msg.type, ['sheet', 'csv'])) onRows(msg);
      break;
    case 'stats':
      if (acceptsViewMessage(msg.type, ['sheet', 'csv'])) onStats(msg);
      break;
    case 'invalidate':
      if (acceptsViewMessage(msg.type, ['sheet', 'csv'])) onInvalidate(msg);
      break;
    case 'markdownUpdate':
      if (acceptsViewMessage(msg.type, ['markdown'])) updateMarkdown(msg);
      break;
    case 'diagram':
      if (acceptsViewMessage(msg.type, ['markdown'])) {
        disposeView();
        mdShowDiagramTab(msg); // 0.2.2 M6: this webview is the tab of one diagram
      }
      break;
    case 'toggleTaskResult':
      if (acceptsViewMessage(msg.type, ['markdown'])) mdOnToggleResult(msg);
      break;
    case 'scrollToFragment':
      if (acceptsViewMessage(msg.type, ['markdown', 'docx'])) mdOnScrollToFragment(msg);
      break;
    case 'slide':
      if (acceptsViewMessage(msg.type, ['pptx'])) onSlide(msg);
      break;
    case 'error':
      showError(msg);
      break;
    // ----- (v0.2.0) editing messages: declared by track F; the owning phase adds its call in its case -----
    case 'editResult':
      mdwOnEditResult(msg); // P6 (ignored unless the view is Markdown)
      if (currentKind() !== 'markdown' && acceptsViewMessage(msg.type, ['sheet', 'csv'])) onEditResult(msg);
      break;
    case 'patch':
      if (acceptsViewMessage(msg.type, ['sheet', 'csv'])) onPatch(msg);
      break;
    case 'editState':
      mdOnEditState(msg); // P6 (ignored unless the view is Markdown)
      if (currentKind() !== 'markdown' && acceptsViewMessage(msg.type, ['sheet', 'csv'])) onEditState(msg);
      break;
    case 'previewSettings':
      mdOnPreviewSettings(msg);
      break;
    case 'recalcState':
      /* P5 */ break;
    case 'findResult':
      if (acceptsViewMessage(msg.type, ['sheet', 'csv'])) onFindResult(msg); // P3 (csv); P4 reuses it
      break;
    case 'filterResult':
      if (acceptsViewMessage(msg.type, ['sheet'])) onFilterResult(msg); // 0.2.2 S5 (FILTER)
      break;
    case 'columnTexts':
      if (acceptsViewMessage(msg.type, ['sheet'])) onColumnTexts(msg); // 0.2.2 S5 (RESIZE auto-fit)
      break;
    case 'flushRequest':
      if (currentKind() === 'sheet') sheetOnFlushRequest(msg.id); // 0.2.1 B5
      else mdwOnFlushRequest(msg.id); // P6
      break;
  }
}

/**
 * @param {string} type
 * @param {string[]} kinds view kinds the message applies to
 * @returns {boolean} false (and a log line) when the webview shows another kind of view
 */
function acceptsViewMessage(type, kinds) {
  const kind = currentKind();
  if (kinds.includes(kind)) return true;
  log('warn', `Ignored a '${type}' message: this webview shows a ${kind || 'not yet initialized'} view.`);
  return false;
}

window.addEventListener('message', (event) => {
  const msg = event.data;
  if (!msg || typeof msg !== 'object' || typeof msg.type !== 'string') return;
  try {
    dispatch(/** @type {HostMessage} */ (msg));
  } catch (err) {
    logError(`Failed to handle the '${msg.type}' message`, err);
    if (msg.type === 'init' || msg.type === 'invalidate' || msg.type === 'markdownUpdate') {
      showError({ message: 'This file could not be rendered.', detail: errorDetail(err), canReopenAsText: canReopenAsText() });
    }
  }
});
window.addEventListener('error', (event) => {
  // Benign browser notice (layout settled on the next frame), not a script failure.
  if (/ResizeObserver loop/.test(String(event.message))) return;
  logError('Uncaught error', event.error ?? event.message);
});
window.addEventListener('unhandledrejection', (event) => logError('Unhandled promise rejection', event.reason));

// Sent once the whole module has evaluated, so every section's top-level state is initialised.
queueMicrotask(() => post({ type: 'ready' }));

// ===== UTILITIES =====

/** Cleanup callbacks of the current view; run when it is replaced (new init, error view). */
/** @type {(() => void)[]} */
const viewDisposers = [];

/** @param {() => void} fn */
function onDispose(fn) {
  viewDisposers.push(fn);
}

function disposeView() {
  while (viewDisposers.length) {
    const fn = viewDisposers.pop();
    try {
      fn?.();
    } catch (err) {
      logError('View cleanup failed', err);
    }
  }
}

/**
 * addEventListener that is undone automatically when the view is disposed.
 * @param {EventTarget} target
 * @param {string} type
 * @param {(event: any) => void} fn
 * @param {AddEventListenerOptions | boolean} [options]
 */
function listen(target, type, fn, options) {
  target.addEventListener(type, fn, options);
  onDispose(() => target.removeEventListener(type, fn, options));
}

/**
 * Document views (Markdown, Word, PDF): when the focus falls to <body> (a round trip through the workbench, e.g. the
 * Explorer and back, or the focused element went away), the view's scroller takes it back as the frame gets the focus
 * again or a key is pressed, so arrow keys, Space and Page Up / Down go on scrolling (like the grid's restoreLostFocus).
 * A key pressed on <body> scrolls the scroller natively once it has the focus.
 * @param {HTMLElement} scroller
 */
function keepScrollerFocus(scroller) {
  const take = () => {
    const focus = document.activeElement;
    if (scroller.isConnected && (!focus || focus === document.body)) scroller.focus({ preventScroll: true });
  };
  listen(window, 'focus', take);
  listen(document, 'keydown', (/** @type {KeyboardEvent} */ e) => {
    if (e.target === document.body) take();
  }, true);
}

/** @param {unknown} err */
function errorDetail(err) {
  if (err instanceof Error) return err.stack || `${err.name}: ${err.message}`;
  return String(err);
}

/**
 * @param {'info' | 'warn' | 'error'} level
 * @param {string} message
 */
function log(level, message) {
  try {
    post({ type: 'log', level, message });
  } catch {
    // The host is gone (panel closing); nothing useful left to do.
  }
}

/**
 * @param {string} message
 * @param {unknown} [err]
 */
function logError(message, err) {
  const text = err === undefined ? message : `${message}: ${errorDetail(err)}`;
  console.error(text);
  log('error', text);
}

function currentKind() {
  return document.body.dataset.kind || '';
}

function canReopenAsText() {
  const kind = currentKind();
  return kind === 'csv' || kind === 'markdown';
}

/** @type {Record<string, string>} */
const HTML_ESCAPES = { '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;' };

/** @param {unknown} s */
function escapeHtml(s) {
  return String(s ?? '').replace(/[&<>"']/g, (ch) => HTML_ESCAPES[ch]);
}

/**
 * Base DOMPurify configuration: data-* attributes, KaTeX MathML, style attributes, checkboxes, target.
 * Like GitHub's sanitizer, document content can neither restyle nor navigate the webview: no <style> (global CSS,
 * CSS-initiated requests), <link> / <meta> / <base>, no <form> (submitting navigates the frame) and no image maps
 * (<area href> navigates the frame past the link routing of the preview).
 */
const SANITIZE_BASE = Object.freeze({
  ADD_TAGS: ['semantics', 'annotation'],
  ADD_ATTR: ['target', 'encoding'],
  FORBID_TAGS: ['style', 'link', 'meta', 'base', 'form', 'map', 'area'],
  ALLOW_DATA_ATTR: true,
});
/** Config keys whose arrays are concatenated with the base ones instead of replacing them. */
const SANITIZE_LIST_KEYS = /** @type {const} */ (['ADD_TAGS', 'ADD_ATTR', 'FORBID_TAGS']);

/**
 * Data attributes VS Code's webview host reads from the page (`data-vscode-context`: context-menu keys and
 * `preventDefaultContextMenuItems`): document content must not set them.
 */
const RESERVED_DATA_ATTR_RE = /^data-vscode-/i;

DOMPurify.addHook('uponSanitizeAttribute', (_node, data) => {
  if (RESERVED_DATA_ATTR_RE.test(data.attrName)) data.keepAttr = false;
});

/**
 * Sanitizes untrusted HTML (rendered Markdown / DOCX). `extraConfig` is merged into the base
 * DOMPurify config; ADD_TAGS / ADD_ATTR / FORBID_TAGS arrays are concatenated instead of replaced.
 * @param {string} html
 * @param {Record<string, any>} [extraConfig]
 * @returns {string}
 */
function sanitize(html, extraConfig) {
  /** @type {Record<string, any>} */
  const config = { ...SANITIZE_BASE, ...extraConfig };
  for (const key of SANITIZE_LIST_KEYS) {
    if (extraConfig && Array.isArray(extraConfig[key])) config[key] = [...SANITIZE_BASE[key], ...extraConfig[key]];
    else config[key] = [...SANITIZE_BASE[key]];
  }
  return String(DOMPurify.sanitize(html, config));
}

/**
 * Small DOM builder: h('div', { class: 'x', onclick: fn, dataset: { a: '1' }, style: 'color:red' }, child, ...).
 * Attributes: class/className, style (string or object), dataset, text, on* (listeners), true → empty
 * attribute, null/undefined/false → skipped. Children: nodes, strings, numbers, nested arrays; nullish and
 * booleans are skipped.
 * @param {string} tag
 * @param {Record<string, any> | null} [attrs]
 * @param {...any} children
 * @returns {HTMLElement}
 */
function h(tag, attrs, ...children) {
  const el = document.createElement(tag);
  if (attrs) {
    for (const [key, value] of Object.entries(attrs)) {
      if (value === null || value === undefined || value === false) continue;
      if (key === 'class' || key === 'className') el.className = String(value);
      else if (key === 'style') {
        if (typeof value === 'string') el.style.cssText = value;
        else Object.assign(el.style, value);
      } else if (key === 'dataset') Object.assign(el.dataset, value);
      else if (key === 'text') el.textContent = String(value);
      else if (key.startsWith('on') && typeof value === 'function') el.addEventListener(key.slice(2).toLowerCase(), value);
      else el.setAttribute(key, value === true ? '' : String(value));
    }
  }
  appendChildren(el, children);
  return el;
}

/**
 * @param {Node} parent
 * @param {any[]} children
 */
function appendChildren(parent, children) {
  for (const child of children) {
    if (child === null || child === undefined || typeof child === 'boolean') continue;
    if (Array.isArray(child)) appendChildren(parent, child);
    else if (child instanceof Node) parent.appendChild(child);
    else parent.appendChild(document.createTextNode(String(child)));
  }
}

/**
 * Element from a trusted, static SVG/HTML string (icons defined in this file only).
 * @param {string} markup
 * @param {string} [className]
 */
function icon(markup, className = 'fv-icon') {
  const span = document.createElement('span');
  span.className = className;
  span.setAttribute('aria-hidden', 'true');
  span.innerHTML = markup;
  return span;
}

const ICONS = {
  chevronLeft: '<svg viewBox="0 0 16 16" width="16" height="16"><path d="M10 3.5 5.5 8l4.5 4.5" fill="none" stroke="currentColor" stroke-width="1.5"/></svg>',
  chevronRight: '<svg viewBox="0 0 16 16" width="16" height="16"><path d="M6 3.5 10.5 8 6 12.5" fill="none" stroke="currentColor" stroke-width="1.5"/></svg>',
  chevronUp: '<svg viewBox="0 0 16 16" width="16" height="16"><path d="M3.5 10 8 5.5l4.5 4.5" fill="none" stroke="currentColor" stroke-width="1.5"/></svg>',
  chevronDown: '<svg viewBox="0 0 16 16" width="16" height="16"><path d="M3.5 6 8 10.5 12.5 6" fill="none" stroke="currentColor" stroke-width="1.5"/></svg>',
  minus: '<svg viewBox="0 0 16 16" width="16" height="16"><path d="M3.5 8h9" stroke="currentColor" stroke-width="1.5" stroke-linecap="round"/></svg>',
  plus: '<svg viewBox="0 0 16 16" width="16" height="16"><path d="M3.5 8h9M8 3.5v9" stroke="currentColor" stroke-width="1.5" stroke-linecap="round"/></svg>',
  eyeClosed: '<svg viewBox="0 0 16 16" width="16" height="16"><path d="M1.5 6.5C3 8.6 5.3 10 8 10s5-1.4 6.5-3.5M4 9l-1.3 1.8M8 10v2.2M12 9l1.3 1.8" fill="none" stroke="currentColor" stroke-width="1.5" stroke-linecap="round"/></svg>',
  info: '<svg viewBox="0 0 16 16" width="16" height="16"><circle cx="8" cy="8" r="6.3" fill="none" stroke="currentColor" stroke-width="1.5"/><path d="M8 7v4.2" stroke="currentColor" stroke-width="1.5" stroke-linecap="round"/><circle cx="8" cy="4.9" r=".9" fill="currentColor"/></svg>',
  error: '<svg viewBox="0 0 24 24"><circle cx="12" cy="12" r="9" fill="none" stroke="currentColor" stroke-width="1.25"/><path d="M12 7.5v5.5M12 16.2v.1" fill="none" stroke="currentColor" stroke-width="1.5"/></svg>',
  close: '<svg viewBox="0 0 16 16" width="16" height="16"><path d="M4 4l8 8M12 4l-8 8" stroke="currentColor" stroke-width="1.5" stroke-linecap="round"/></svg>',
  more: '<svg viewBox="0 0 16 16" width="16" height="16" fill="currentColor"><circle cx="3.5" cy="8" r="1.25"/><circle cx="8" cy="8" r="1.25"/><circle cx="12.5" cy="8" r="1.25"/></svg>',
  emptyFile: '<svg viewBox="0 0 24 24"><path d="M13.5 3H7a2 2 0 0 0-2 2v14a2 2 0 0 0 2 2h10a2 2 0 0 0 2-2V8.5zM13.5 3v5.5H19M9 13h6M9 16.5h3.5" fill="none" stroke="currentColor" stroke-width="1.25"/></svg>',
  lock: '<svg viewBox="0 0 24 24"><rect x="4.5" y="10.5" width="15" height="10" rx="2" fill="none" stroke="currentColor" stroke-width="1.25"/><path d="M8 10.5V7a4 4 0 0 1 8 0v3.5M12 14.5v2" fill="none" stroke="currentColor" stroke-width="1.25"/></svg>',
};

/**
 * Trailing-edge debounce with cancel() and flush().
 * @template {any[]} A
 * @param {(...args: A) => void} fn
 * @param {number} ms
 * @returns {((...args: A) => void) & { cancel(): void, flush(): void }}
 */
function debounce(fn, ms) {
  /** @type {ReturnType<typeof setTimeout> | undefined} */
  let timer;
  /** @type {A | null} */
  let pending = null;
  const run = () => {
    timer = undefined;
    const args = pending;
    pending = null;
    if (args) fn(...args);
  };
  /** @param {A} args */
  const debounced = (...args) => {
    pending = args;
    if (timer !== undefined) clearTimeout(timer);
    timer = setTimeout(run, ms);
  };
  debounced.cancel = () => {
    if (timer !== undefined) clearTimeout(timer);
    timer = undefined;
    pending = null;
  };
  debounced.flush = () => {
    if (timer !== undefined) {
      clearTimeout(timer);
      run();
    }
  };
  return debounced;
}

/**
 * @param {number} value
 * @param {number} lo
 * @param {number} hi
 */
function clamp(value, lo, hi) {
  return value < lo ? lo : value > hi ? hi : value;
}

/** Reads one top-level key of the persisted webview state. @param {string} key */
function getStateKey(key) {
  const state = vscode.getState();
  return state && typeof state === 'object' ? state[key] : undefined;
}

/**
 * Persists one top-level key of the webview state, keeping the other keys.
 * @param {string} key
 * @param {unknown} value
 */
function setStateKey(key, value) {
  const state = vscode.getState();
  vscode.setState({ ...(state && typeof state === 'object' ? state : {}), [key]: value });
}

const IS_MAC = /Mac|iPhone|iPad/.test(navigator.platform || navigator.userAgent);

/**
 * The "More" button of a bar: shown in a narrow panel only (CSS), it lists the tools of the bar that the CSS hides there
 * (.fv-overflow). An entry clicks its button, so there is one place for the names, shortcuts, states and actions. The menu
 * follows the buttons while it is open, and stays open after a zoom step (.fv-zoom-btn). data-value: a value to show.
 * @param {() => HTMLElement} getBar
 * @returns {HTMLButtonElement}
 */
function buildMoreButton(getBar) {
  /** @type {HTMLElement | null} */
  let menu = null;
  let update = () => {};
  const follow = new MutationObserver(() => update());
  const close = (focusBack = false) => {
    const open = menu;
    if (!open) return;
    menu = null; // first: removing the focused menu fires its focusout
    follow.disconnect();
    open.remove();
    btn.setAttribute('aria-expanded', 'false');
    if (focusBack) btn.focus({ preventScroll: true });
  };
  const open = () => {
    const tools = /** @type {HTMLButtonElement[]} */ ([...getBar().querySelectorAll('button')]).filter((b) => b.offsetParent === null);
    const items = tools.map((tool) =>
      h(
        'button',
        {
          class: 'fv-menu-item',
          type: 'button',
          role: tool.hasAttribute('aria-pressed') ? 'menuitemcheckbox' : 'menuitem',
          onclick: () => {
            if (tool.disabled) return;
            if (!tool.matches('.fv-zoom-btn')) close(true);
            tool.click();
          },
        },
        h('span', { class: 'fv-menu-label' }),
        h('span', { class: 'fv-menu-hint' }, /\(([^()/]+).*\)$/.exec(tool.title)?.[1].trim()),
      ),
    );
    update = () =>
      tools.forEach((tool, i) => {
        const item = items[i];
        const { value } = tool.dataset;
        /** @type {HTMLElement} */ (item.firstChild).textContent = `${tool.getAttribute('aria-label')?.replace(/ \(.*\)$/, '')}${value ? ` (${value})` : ''}`;
        item.classList.toggle('fv-menu-disabled', tool.disabled);
        item.setAttribute('aria-disabled', String(tool.disabled));
        if (tool.hasAttribute('aria-pressed')) item.setAttribute('aria-checked', String(tool.getAttribute('aria-pressed')));
      });
    update();
    follow.observe(getBar(), { subtree: true, attributes: true });
    menu = h('div', { class: 'fv-menu', role: 'menu', 'aria-label': 'More' }, items);
    menu.addEventListener('keydown', (e) => {
      const at = items.findIndex((el) => el === document.activeElement);
      const next = { ArrowDown: at + 1, ArrowUp: at - 1 + items.length, Home: 0, End: items.length - 1 }[e.key];
      if (e.key === 'Escape' || e.key === 'Tab') close(true);
      else if (next !== undefined) items[next % items.length].focus();
      else return;
      e.preventDefault();
      e.stopPropagation();
    });
    menu.addEventListener('focusout', (e) => {
      const to = e.relatedTarget;
      if (!(to instanceof Node && (menu?.contains(to) || btn.contains(to)))) close();
    });
    root.append(menu);
    const r = btn.getBoundingClientRect();
    menu.style.left = `${clamp(r.right - menu.offsetWidth, 4, Math.max(4, window.innerWidth - menu.offsetWidth - 4))}px`;
    menu.style.top = `${r.bottom + 4}px`;
    menu.style.maxHeight = `calc(100vh - ${r.bottom + 8}px)`;
    btn.setAttribute('aria-expanded', 'true');
    items[0]?.focus({ preventScroll: true });
  };
  const btn = /** @type {HTMLButtonElement} */ (
    h('button', { class: 'fv-icon-btn fv-more', type: 'button', title: 'More', 'aria-label': 'More', 'aria-haspopup': 'menu', 'aria-expanded': 'false', onclick: () => (menu ? close(true) : open()) }, icon(ICONS.more))
  );
  listen(window, 'resize', () => close());
  onDispose(() => close());
  return btn;
}

/** Is the panel so narrow that the side panel (outline, thumbnails) lies over the file? (.fv-side in viewer.css) */
const sideFloats = () => window.matchMedia('(max-width: 480px)').matches;

/**
 * A side panel that lies over the file is open for a moment only: it starts closed, and closes with Escape or a click in
 * the file. The user's choice for a wide panel stays as it is and shows again when there is room.
 * @param {HTMLElement} panel
 * @param {HTMLElement} btn its button in the toolbar
 * @param {HTMLElement} file what lies beside / under the panel
 * @param {(open: boolean) => void} show shows / hides the panel, saves nothing
 * @param {() => boolean} openWhenWide
 */
function wireSidePanel(panel, btn, file, show, openWhenWide) {
  const covers = () => sideFloats() && !panel.hidden;
  listen(window.matchMedia('(max-width: 480px)'), 'change', () => show(!sideFloats() && openWhenWide()));
  listen(file, 'pointerdown', () => {
    if (covers()) show(false);
  });
  listen(document, 'keydown', (/** @type {KeyboardEvent} */ e) => {
    if (e.key !== 'Escape' || e.defaultPrevented || e.target instanceof HTMLInputElement || !covers()) return;
    e.preventDefault();
    e.stopPropagation();
    show(false);
    btn.focus({ preventScroll: true });
  });
}

// ===== ERROR VIEW =====

/**
 * The page for a file with nothing to show.
 * @param {string} title
 * @param {string} text
 */
function buildEmpty(title, text) {
  return h('div', { class: 'fv-empty fv-state', role: 'status' }, icon(ICONS.emptyFile, 'fv-state-icon'), h('h2', { class: 'fv-state-title' }, title), h('p', { class: 'fv-state-text' }, text));
}

/**
 * Replaces the whole view with an error panel (never a blank page). Accepts the host's `error` message
 * or a plain string. csv/md offer "Reopen as Text", xlsx/docx "Reveal in Explorer".
 * @param {string | ErrorInfo} msg
 */
function showError(msg) {
  /** @type {ErrorInfo} */
  const info = typeof msg === 'string' ? { message: msg } : msg;
  disposeView();
  const textAction = info.canReopenAsText ?? canReopenAsText();
  const action = textAction
    ? h('button', { class: 'fv-btn', type: 'button', onclick: () => post({ type: 'reopenAsText' }) }, 'Reopen as Text')
    : h('button', { class: 'fv-btn', type: 'button', onclick: () => post({ type: 'revealInExplorer' }) }, IS_MAC ? 'Reveal in Finder' : 'Reveal in Explorer');
  const view = h(
    'div',
    { class: 'fv-error fv-state', role: 'alert' },
    icon(ICONS.error, 'fv-state-icon fv-error-icon'),
    h('h2', { class: 'fv-state-title' }, 'This file cannot be shown'),
    h('p', { class: 'fv-error-message fv-state-text' }, info.message || 'An unknown error occurred.'),
    h('p', { class: 'fv-state-text' }, textAction ? 'Your file is not changed. You can open it as text to read or repair it.' : 'Your file is not changed. You can try to open it in another app.'),
    h('div', { class: 'fv-error-actions' }, action),
    info.detail ? h('details', { class: 'fv-error-detail' }, h('summary', null, 'Technical details'), h('pre', { tabindex: '0' }, info.detail)) : null,
  );
  root.className = 'fv-error-app';
  root.replaceChildren(view);
  onDispose(() => root.classList.remove('fv-error-app'));
  action.focus();
}

// ===== GRID =====
//
// Virtual spreadsheet grid (xlsx read-only in phase 1, csv/tsv).
//
// Geometry: a single native scroll container (.fv-scroller) holds a content box as large as the sheet.
// Four panes keep the headers and frozen rows/columns in place with `position: sticky`, so the browser's
// compositor moves them in lock-step with the scroll position (no scroll-linked JS jitter):
//
//   corner band (sticky top+left): select-all corner, frozen column/row headers, frozen×frozen cells
//   top band    (sticky top):      column headers + frozen-row cells of the scrolling columns
//   left band   (sticky left):     row headers + frozen-column cells of the scrolling rows
//   main layer  (scrolls):         every other cell
//
// All panes position their children in "content coordinates" — x = rowHeaderWidth + colLeft[c],
// y = colHeaderHeight + rowTop[r] — minus the pane origin, so one set of layout math serves all four.
// Only cells in the visible window (+ overscan) exist in the DOM; elements are keyed per cell and recycled
// while scrolling, and everything is (re)painted from a requestAnimationFrame callback. Sizes are CSS px
// already multiplied by the sheet zoom. Very tall sheets (big CSVs) map the native scroll range onto the
// virtual height (Chromium caps element sizes at ~33M px). Right-to-left sheets mirror the whole scroller
// and flip only glyph runs back, so every geometric rule above holds unchanged (pointer x and the
// left/right arrow keys go through scrollerX / L.rtl). No DOM measuring: text widths (overflow, ###,
// shrink-to-fit) come from a cached canvas context, and only when a cheap bound says it matters.

const MAX_ROWS = 1048576;
const MAX_COLS = 16384;
const BLOCK_ROWS = 256;
const MAX_CACHED_BLOCKS = 160;
const MAX_INFLIGHT = 3;
const REQUEST_TIMEOUT_MS = 20000;
const DIRECT_CHUNK_ROWS = 4096;
/** Most rows of one column-limited copy request (fetchRows; the host serves at most 10,000 rows per getRows). */
const DIRECT_CHUNK_MAX_ROWS = 8192;
const OVERSCAN_X = 160;
const OVERSCAN_Y = 240;
const PAD_ROWS = 200;
const PAD_COLS = 30;
/** Navigating this close to the end of the layout grows it (growLayout). */
const GROW_MARGIN_ROWS = 10;
const GROW_MARGIN_COLS = 3;
const MIN_ZOOM = 10;
const MAX_ZOOM = 400;
/** Zoom change per Ctrl+wheel notch, as in Excel (the status-bar − / + buttons step by 10). */
const WHEEL_ZOOM_STEP = 15;
const MAX_SCROLL_HEIGHT = 10_000_000;
const REBASE_PX = 1_000_000;
const REGION_SNAP = 512;
const GRID_SNAP_ROWS = 64;
const GRID_SNAP_COLS = 16;
const STATS_DEBOUNCE_MS = 100;
const COPY_CELL_LIMIT = 2_000_000;
/** Cells one countCells request may cover (the host stops counting at 2,000,000). */
const PROBE_CELLS = 1_500_000;
const TOOLTIP_DELAY_MS = 350;
/** @type {CellData[]} */
const NO_CELLS = [];

/**
 * @typedef {object} Layout
 * @property {number} z          zoom factor (1 = 100%)
 * @property {number} nRows      rows in the layout (used range + padding)
 * @property {number} nCols
 * @property {Float64Array} rowTop   prefix sums of row heights, length nRows + 1 (hidden rows = 0)
 * @property {Float64Array} colLeft  prefix sums of column widths, length nCols + 1
 * @property {number} fr         frozen rows
 * @property {number} fc         frozen columns
 * @property {number} hdrW       row header width
 * @property {number} hdrH       column header height
 * @property {number} A          top band height (hdrH + frozen rows)
 * @property {number} B          left band width (hdrW + frozen cols)
 * @property {number} W          content width
 * @property {number} H          virtual content height
 * @property {number} Hc         real (capped) content height
 * @property {boolean} scaled    H > Hc: scroll positions are mapped onto the virtual height
 * @property {Int32Array} colStyle   column default style per column (0 = none)
 * @property {boolean} colStyleVisual  some column default style paints (fill/border)
 * @property {boolean} showGrid
 * @property {boolean} rtl       right-to-left sheet (the scroller is mirrored)
 * @property {number} hdrFont    header font size, px
 */

/**
 * @typedef {object} SheetView
 * @property {number} index
 * @property {SheetMeta} meta
 * @property {number} zoom            percent
 * @property {Layout | null} L
 * @property {number} maxR            Excel row limit (or rowCount for bigger CSVs)
 * @property {number} maxC
 * @property {Map<number, number[]>} mergeIndex   256-row bucket → indexes into meta.merges
 * @property {Cell} ext               farthest cell navigated to: the layout reaches it (Excel's scroll range grows the same way)
 * @property {Selection} sel
 * @property {number} scrollTop       virtual scroll position
 * @property {number | undefined} renderY  scroll position of the last frame (direction for the prefetch)
 * @property {number} scrollDir       1 = scrolling down, -1 = up, 0 = not scrolled yet
 * @property {number} scrollLeft
 * @property {{ x: number, y: number, w: number, h: number, src: string }[]} images  content-coordinate rects
 * @property {[number, number][]} [filterHidden]  (0.2.2) rows [start, end) hidden by this panel's column filter (FILTER)
 */

/** @typedef {{ r: number, c: number }} Cell */
/**
 * `anchor` = fixed corner and `cursor` = moving corner of the last range (Shift+Arrow / Shift+click extend it). After a
 * plain move onto a merged cell, `active` is the merge's top-left cell and `cursor` the position inside the merge the
 * move arrived at, so the next arrow key keeps the row / column like Excel.
 * @typedef {{ ranges: Range[], active: Cell, anchor: Cell, cursor: Cell }} Selection
 */

/**
 * `_xk`: keys of extra elements a cell element owns in the same recycler (its overflow mask), kept alive with it.
 * @typedef {HTMLElement & { _f?: number, _dv?: number, _css?: string, _cls?: string, _html?: string, _xk?: string[] }} RcEl
 * @typedef {{ parent: HTMLElement, tag: string, map: Map<number | string, RcEl>, pool: RcEl[], frame: number }} Recycler
 */

/**
 * @typedef {object} Pane
 * @property {string} name
 * @property {HTMLElement} el    layer element; children use content coordinates minus (ox, oy)
 * @property {number} ox
 * @property {number} oy
 * @property {number} base       re-base offset for very tall sheets
 * @property {Recycler} grid     gridlines + loading placeholders
 * @property {Recycler} cells
 * @property {Recycler} imgs
 * @property {Recycler} sel
 * @property {Recycler} hdrs
 * @property {string} sigCells
 * @property {string} sigSel
 * @property {string} sigHdr
 * @property {string} sigImg
 */

/**
 * @typedef {object} StyleInfo
 * @property {string} css        fill, font, colour declarations
 * @property {string} vcls       vertical alignment class suffix
 * @property {boolean} hasFill
 * @property {string} bg         background colour of the fill ('' = none, or a gradient only)
 * @property {boolean} visual    paints even when empty (fill, border or diagonal)
 * @property {'left' | 'center' | 'right' | 'justify' | 'distributed' | 'fill' | 'centerContinuous' | undefined} h
 *   Excel's horizontal alignment; undefined = General
 * @property {boolean} wrap      wrap text (also implied by justify / distributed alignment)
 * @property {boolean} shrink
 * @property {number} indent     px
 * @property {number | 'vertical'} rot
 * @property {Edge | null} top
 * @property {Edge | null} right
 * @property {Edge | null} bottom
 * @property {Edge | null} left
 * @property {string} font       canvas font shorthand (text measuring)
 * @property {number} fontPx
 * @property {string} family     CSS font-family list
 * @property {boolean} bold
 * @property {boolean} italic
 * @property {boolean} autoColor  font colour is "Automatic" (black / unset)
 * @property {string | undefined} fontColor  the workbook's font colour (unadjusted)
 * @property {boolean} strikeIn  strikethrough drawn on an inner span (the cell's own text-decoration is a double underline)
 * @property {'superscript' | 'subscript' | undefined} va
 */
/** @typedef {{ w: number, css: string, rank: number }} Edge  rank: Excel's precedence on a shared edge (BORDER_RANK) */

/**
 * @typedef {object} GridDom
 * @property {HTMLElement} scroller
 * @property {HTMLElement} content
 * @property {HTMLElement} bandTop
 * @property {HTMLElement} bandCorner
 * @property {HTMLElement} bandLeft
 * @property {{ main: Pane, top: Pane, left: Pane, corner: Pane }} panes
 * @property {HTMLElement[]} frozenH   frozen-row separator lines (top band, corner)
 * @property {HTMLElement[]} frozenV   frozen-column separator lines (left band, corner)
 * @property {HTMLElement} cornerBtn
 * @property {HTMLInputElement} nameBox
 * @property {HTMLElement} formula
 * @property {HTMLElement} tabStrip
 * @property {HTMLElement} tabNav
 * @property {HTMLButtonElement} tabPrev
 * @property {HTMLButtonElement} tabNext
 * @property {HTMLButtonElement} hiddenBtn
 * @property {HTMLButtonElement} tabAdd    (0.2.2) "+" new sheet (SHEET TABS: menu, rename, drag)
 * @property {HTMLElement} toolbar         (0.2.2) formatting toolbar (TOOLBAR)
 * @property {HTMLButtonElement[]} toolButtons  its buttons, in TOOL_ITEMS order
 * @property {HTMLButtonElement} toolMore   its More button (the controls that do not fit)
 * @property {HTMLButtonElement} findBtn    opens Find (FORMULA BAR)
 * @property {HTMLElement} statusMsg
 * @property {HTMLElement} statusStats
 * @property {HTMLElement} statusInfo
 * @property {HTMLElement} statusFilter  (0.2.2) which columns of the sheet are filtered
 * @property {HTMLButtonElement} zoomLabel
 * @property {HTMLElement} tooltip
 * @property {HTMLElement} ariaRow    screen-reader structure of the grid: role=row holding the active cell
 * @property {HTMLElement} ariaCell   role=gridcell, the scroller's aria-activedescendant
 * @property {HTMLElement} ariaDesc   description of the active cell (note, link target)
 * @property {HTMLElement | null} menu
 * @property {HTMLElement | null} banner
 * @property {HTMLElement} [statusMode]
 * @property {HTMLElement} formulaBar
 * @property {HTMLElement} tabBar
 * @property {HTMLElement} statusBar
 */

/**
 * @typedef {object} GridState
 * @property {'sheet' | 'csv'} kind
 * @property {string} fileName
 * @property {boolean} readOnly
 * @property {WorkbookMeta} meta
 * @property {CellStyle[]} styles      style table (grows with `rows` replies)
 * @property {number} sheet            active sheet index (-1 while the workbook has no worksheets)
 * @property {Map<number, SheetView>} views
 * @property {Set<number>} revealed    hidden sheets shown for viewing
 * @property {Map<number, StyleInfo>} styleCache
 * @property {number} styleZoom        zoom the style cache was built for
 * @property {boolean} dark
 * @property {string | undefined} defaultFontColor
 * @property {number} dataVersion
 * @property {number} selVersion
 * @property {number} layoutVersion
 * @property {number} viewW
 * @property {number} viewH
 * @property {{ view: SheetView, ranges: Range[] } | null} [copied]  the ranges copied last: a dashed border until Escape or an edit
 * @property {any} saved               persisted view state
 * @property {GridDom} dom
 * @property {boolean} wired            the grid's events are wired (first mountGrid)
 * @property {boolean} renderQueued
 * @property {number} statsSeq
 * @property {StatsRequest | null} statsReq  selection statistics being gathered (scheduleStats)
 * @property {{ mode: 'cells' | 'rows' | 'cols' | 'deselect', x: number, y: number, raf: number, anchor: number, last: number, frozenR: boolean, frozenC: boolean, deselect?: { from: Cell, base: Selection, to: Cell } } | null} drag
 *   frozenR / frozenC: the drag started in the frozen rows / columns (else it auto-scrolls instead of entering them);
 *   deselect: Ctrl+drag from a selected cell (deselectCells) - the cell, the selection before, the cell last hovered
 * @property {{ key: string, timer: ReturnType<typeof setTimeout> | undefined }} hover
 * @property {boolean} keyNav           the last selection change came from the keyboard (shows the active cell's note / link)
 * @property {{ rows: [number, number, boolean][], cols: [number, number, boolean][] }} hdrSel
 * @property {number} zoomWheelAt
 * @property {CellBox | null} cellBox   read-only cell text box opened by a double-click (CELL TEXT BOX)
 * @property {HTMLElement | null} lostFocus  the grid or the cell text box whose focus went to <body> (see wireGridEvents)
 * @property {string | undefined} bannerText  lossy-content banner the host sent last (init / invalidate), even if dismissed
 * @property {boolean} [bannerAction]   the banner carries an "Edit anyway" button
 * @property {EditState} editState      what the host says about editing (init / invalidate / editState)
 * @property {number} version           the host's document version this grid has seen (contract §2.7)
 * @property {Map<number, Map<number, Map<number, string>>>} overlay  pending cell texts by sheet, row and column (EDITING)
 * @property {EditMessage | null} inFlightEdit  the one edit asked of the host and not answered yet
 * @property {(EditMessage | CommandMessage)[]} sendQueue  edits and commands waiting for it, in order
 * @property {{ format: string, delimiter: string } | undefined} delimited  csv: the format and delimiter in use (' ' = runs of spaces: no column edits)
 */

/** @type {GridState | null} */
let G = null;

/** Active sheet view. Only called while a grid is shown. */
function activeView() {
  const g = /** @type {GridState} */ (G);
  return /** @type {SheetView} */ (g.views.get(g.sheet));
}

/** @param {GridInitMessage} msg */
function showGrid(msg) {
  const meta = msg.meta;
  const saved = getStateKey('grid');
  const dom = buildGridDom(msg);
  G = {
    kind: msg.kind,
    fileName: msg.fileName,
    readOnly: msg.readOnly !== false,
    meta,
    styles: meta.styles.slice(),
    sheet: -1,
    views: new Map(),
    revealed: new Set(),
    styleCache: new Map(),
    styleZoom: 0,
    dark: isDarkTheme(),
    defaultFontColor: normColor(meta.styles[0]?.font?.color),
    dataVersion: 1,
    selVersion: 1,
    layoutVersion: 1,
    viewW: 0,
    viewH: 0,
    saved: saved && typeof saved === 'object' && saved.file === msg.fileName ? saved : null,
    dom,
    wired: false,
    renderQueued: false,
    statsSeq: 0,
    statsReq: null,
    drag: null,
    hover: { key: '', timer: undefined },
    keyNav: false,
    hdrSel: { rows: [], cols: [] },
    zoomWheelAt: 0,
    cellBox: null,
    lostFocus: null,
    bannerText: msg.banner,
    bannerAction: !!msg.editState?.canEditAnyway,
    version: msg.version ?? 0,
    // A host that sends no editState (0.1.2, test hosts) says it by `readOnly`.
    editState: msg.editState || (msg.readOnly !== false ? { editable: false } : { editable: true, kinds: ['setCells', 'clear'] }),
    overlay: new Map(),
    inFlightEdit: null,
    sendQueue: [],
    delimited: msg.kind === 'csv' ? msg.delimited : undefined,
  };
  resetRowCache();
  rowCache.metaFloor = rowCache.reqSeq;
  lastRegion = { sheet: -1, version: -1 };
  onDispose(() => {
    closeCellBox('close', false);
    hideTooltip();
    closeMenu();
    disposeFindBar();
    closeFilter(false);
    cancelTabTools();
    cancelResize();
    editRollback.clear();
    saveGridState.flush();
    scheduleStats.cancel();
    announceActive.cancel();
    resetRowCache();
    G = null;
    root.classList.remove('fv-grid-app');
  });

  if (!meta.sheets.length) {
    showNoSheets(msg.banner);
    return;
  }

  mountGrid(msg.banner);

  const g = /** @type {GridState} */ (G);
  // Hidden sheets this panel had revealed for viewing stay revealed (the active one may be among them).
  if (g.saved && Array.isArray(g.saved.revealed)) {
    for (const name of g.saved.revealed) {
      const index = meta.sheets.findIndex((s) => sheetKey(s) === name || s.name === name);
      if (index >= 0 && meta.sheets[index].state !== 'visible') g.revealed.add(index);
    }
  }
  // Initial sheet: the one persisted for this panel, else the workbook's active sheet. A hidden active sheet is shown
  // revealed (Excel opens the file on it, unhiding it); any other hidden one gives way to the first visible sheet.
  let first = -1;
  if (g.saved && typeof g.saved.activeSheet === 'string') first = meta.sheets.findIndex((s) => sheetKey(s) === g.saved.activeSheet || s.name === g.saved.activeSheet);
  if (first < 0) {
    first = clamp(meta.activeSheet | 0, 0, meta.sheets.length - 1);
    if (meta.sheets[first].state === 'hidden') g.revealed.add(first);
  }
  if (meta.sheets[first].state !== 'visible' && !g.revealed.has(first)) {
    const visible = meta.sheets.findIndex((s) => s.state === 'visible');
    if (visible >= 0) first = visible;
    else g.revealed.add(first);
  }
  activateSheet(first, true);
  dom.scroller.focus({ preventScroll: true });
}

/**
 * A workbook without worksheets: ExcelJS reads only worksheets, so these are files whose sheets are all chart
 * sheets (or dialog / macro sheets). The lossy-content banner still says what is not shown.
 * @param {string | undefined} banner
 */
function showNoSheets(banner) {
  root.className = 'fv-grid-app';
  root.replaceChildren(
    ...(banner ? [buildBanner(banner, null)] : []),
    buildEmpty('This workbook has no worksheets to show', 'Its sheets are chart sheets (or other sheet types) that FileStudio does not display.'),
  );
}

/**
 * Puts the grid (banner, formula bar, scroller, tabs, status bar) into #app; the first time also wires its events.
 * Also brings the grid back when worksheets return after showNoSheets (invalidate).
 * @param {string | undefined} banner
 */
function mountGrid(banner) {
  const g = /** @type {GridState} */ (G);
  root.className = 'fv-grid-app';
  root.replaceChildren(...buildGridApp({ banner, editState: g.editState }, g.dom));
  g.viewW = g.dom.scroller.clientWidth;
  g.viewH = g.dom.scroller.clientHeight;
  if (!g.wired) {
    g.wired = true;
    wireGridEvents();
  }
}

/**
 * Builds the grid's DOM skeleton (no data yet).
 * @param {GridInitMessage} msg
 * @returns {GridDom}
 */
function buildGridDom(msg) {
  const panes = { main: makePane('main'), top: makePane('top'), left: makePane('left'), corner: makePane('corner') };
  const cornerBtn = h('div', { class: 'fv-corner', title: 'Select all', role: 'button', 'aria-label': 'Select all cells' });
  panes.corner.el.append(cornerBtn);
  const frozenH = [h('div', { class: 'fv-frz fv-frz-h' }), h('div', { class: 'fv-frz fv-frz-h' })];
  const frozenV = [h('div', { class: 'fv-frz fv-frz-v' }), h('div', { class: 'fv-frz fv-frz-v' })];
  const bandCorner = h('div', { class: 'fv-band fv-band-corner' }, panes.corner.el, frozenH[1], frozenV[1]);
  const bandTop = h('div', { class: 'fv-band fv-band-top' }, panes.top.el, frozenH[0], bandCorner);
  const bandLeft = h('div', { class: 'fv-band fv-band-left' }, panes.left.el, frozenV[0]);
  // The painted panes are presentation only. Screen readers get a grid whose single row holds the active cell
  // (aria-activedescendant, updated by announceActive): a virtual grid cannot expose every cell.
  const content = h('div', { class: 'fv-content', 'aria-hidden': 'true' }, panes.main.el, bandTop, bandLeft);
  const ariaCell = h('div', { role: 'gridcell', id: 'fv-grid-cell-0', 'aria-selected': 'true', 'aria-describedby': 'fv-grid-desc' });
  const ariaRow = h('div', { class: 'fv-sr-only', role: 'row' }, ariaCell);
  const scroller = h(
    'div',
    {
      class: 'fv-scroller fv-no-frame', // no focus frame when the file opens or after a click (wireGridEvents)
      tabindex: '0',
      role: 'grid',
      'aria-readonly': 'true',
      'aria-multiselectable': 'true',
      'aria-label': `${msg.fileName} spreadsheet`,
      'aria-activedescendant': ariaCell.id,
    },
    ariaRow,
    content,
  );
  const fb = buildFormulaBar();
  const tabs = buildTabBar();
  tabs.bar.hidden = msg.kind === 'csv'; // one sheet, and the editor tab shows its name
  const tb = buildToolbar();
  const status = buildStatusBar(msg);
  return {
    scroller,
    content,
    bandTop,
    bandCorner,
    bandLeft,
    panes,
    frozenH,
    frozenV,
    cornerBtn,
    nameBox: fb.nameBox,
    formula: fb.formula,
    tabStrip: tabs.strip,
    tabNav: tabs.nav,
    tabPrev: tabs.prev,
    tabNext: tabs.next,
    hiddenBtn: tabs.hiddenBtn,
    tabAdd: tabs.addBtn,
    toolbar: tb.bar,
    toolButtons: tb.buttons,
    toolMore: tb.more,
    findBtn: fb.findBtn,
    statusMsg: status.msg,
    statusStats: status.stats,
    statusInfo: status.info,
    statusFilter: status.filter,
    statusMode: status.mode,
    zoomLabel: status.zoomLabel,
    tooltip: h('div', { class: 'fv-tooltip', role: 'tooltip', hidden: true }),
    ariaRow,
    ariaCell,
    ariaDesc: h('div', { class: 'fv-sr-only', id: 'fv-grid-desc' }),
    menu: null,
    banner: null,
    formulaBar: fb.bar,
    tabBar: tabs.bar,
    statusBar: status.bar,
  };
}

/**
 * Top-level children of #app for the grid view.
 * @param {{ banner?: string, editState?: EditState }} msg  lossy-content banner text (GridInitMessage.banner)
 * @param {GridDom} dom
 */
function buildGridApp(msg, dom) {
  /** @type {HTMLElement[]} */
  const parts = [];
  const text = gridBannerText(msg.banner, msg.editState?.canEditAnyway);
  if (text) parts.push(buildGridBanner(text, dom, msg.editState?.canEditAnyway ? { label: 'Edit anyway', onClick: () => post({ type: 'editAnyway' }) } : null));
  parts.push(dom.toolbar, dom.formulaBar, h('div', { class: 'fv-grid-host' }, dom.scroller), dom.tabBar, dom.statusBar, dom.tooltip, dom.ariaDesc);
  return parts;
}

/**
 * The banner text: the host's lossy-content text, else the "Edit anyway" offer (CSV sends no banner text, and the
 * button lives in the banner).
 * @param {string | undefined} text @param {unknown} offer  EditState.canEditAnyway
 */
function gridBannerText(text, offer) {
  if (text || !offer || typeof offer !== 'object') return text;
  const o = /** @type {{ title?: string, details?: string[] }} */ (offer);
  return [o.title, ...(o.details || [])].filter(Boolean).join(' ');
}

/**
 * The grid's lossy-content banner (kept in dom.banner).
 * @param {string} text @param {GridDom} dom
 * @param {{ label: string, onClick: () => void } | null} [action]
 */
function buildGridBanner(text, dom, action = null) {
  dom.banner = buildBanner(text, () => {
    dom.banner = null;
    // The Dismiss button had focus: give it back to the grid instead of losing it to <body>.
    G?.dom.scroller.focus({ preventScroll: true });
  }, action);
  return dom.banner;
}

/**
 * After a reload (InvalidateMessage.banner): shows, replaces or removes the lossy-content banner, on the grid or on the
 * "no worksheets" page, so it says what the reloaded file holds (a chart added or removed on disk). A banner the user
 * dismissed stays dismissed while the host sends the same text.
 * @param {string | undefined} text
 * @param {boolean | object} [canEditAnyway]
 */
function updateBanner(text, canEditAnyway) {
  const g = G;
  if (!g) return;
  const canEdit = canEditAnyway !== undefined ? !!canEditAnyway : !!g.editState?.canEditAnyway;
  if (text === g.bannerText && canEdit === g.bannerAction) return;
  g.bannerText = text;
  g.bannerAction = canEdit;
  const focused = document.activeElement;
  root.querySelector(':scope > .fv-banner')?.remove();
  g.dom.banner = null;
  const action = canEdit ? { label: 'Edit anyway', onClick: () => post({ type: 'editAnyway' }) } : null;
  const shown = gridBannerText(text, canEdit ? canEditAnyway ?? g.editState?.canEditAnyway : undefined);
  if (shown) root.prepend(g.dom.scroller.isConnected ? buildGridBanner(shown, g.dom, action) : buildBanner(shown, null, action));
  // Removing a banner whose Dismiss button had the focus would drop it to <body>.
  if (focused instanceof HTMLElement && !focused.isConnected && g.dom.scroller.isConnected) g.dom.scroller.focus({ preventScroll: true });
}

/**
 * Lossy-content banner with a Dismiss button and optional action button.
 * @param {string} text @param {(() => void) | null} onDismiss called after the banner is removed
 * @param {{ label: string, onClick: () => void } | null} [action]
 */
function buildBanner(text, onDismiss, action = null) {
  // A banner with an action ("Edit anyway") cannot be dismissed: dismissing it would take away the only way to edit.
  const actionBtn = action ? h('button', { class: 'fv-btn fv-banner-action', type: 'button', onclick: () => action.onClick() }, action.label) : null;
  const banner = h(
    'div',
    { class: 'fv-banner', role: 'status' },
    icon(ICONS.info),
    h('span', { class: 'fv-banner-text', title: text }, text),
    actionBtn,
    actionBtn
      ? null
      : h(
          'button',
          {
            class: 'fv-icon-btn fv-banner-close',
            type: 'button',
            title: 'Dismiss',
            'aria-label': 'Dismiss',
            onclick: () => {
              banner.remove();
              onDismiss?.();
            },
          },
          icon(ICONS.close),
        ),
  );
  return banner;
}

function wireGridEvents() {
  const g = /** @type {GridState} */ (G);
  const sc = g.dom.scroller;
  listen(sc, 'scroll', onGridScroll, { passive: true });
  listen(sc, 'mousedown', onGridMouseDown);
  // After a click the active cell alone shows the focus (no frame), until the focus goes elsewhere in the page.
  listen(sc, 'mousedown', () => sc.classList.add('fv-no-frame'));
  listen(sc, 'blur', () => sc.classList.toggle('fv-no-frame', sc.classList.contains('fv-no-frame') && !document.hasFocus()));
  listen(sc, 'mousemove', onGridHover);
  listen(sc, 'mouseleave', () => {
    hoverReset();
    resizeHover(-1, -1);
  });
  listen(sc, 'keydown', onGridKeyDown);
  listen(sc, 'wheel', onGridWheel, { passive: false });
  listen(sc, 'dblclick', onGridDblClick);
  listen(sc, 'contextmenu', onGridContextMenu);
  // The Menu key opens our menu on keydown and the browser's `contextmenu` event follows on key up, aimed at the focused menu
  // item: it must not reach VS Code (which would show its own menu and take the focus away). Capture phase, before VS Code.
  listen(
    document,
    'contextmenu',
    (e) => {
      if (Date.now() - ctxKeyAt < 800) {
        e.preventDefault();
        e.stopPropagation();
      }
    },
    true,
  );
  listen(sc, 'paste', onGridPaste);
  listen(window, 'mousemove', onWindowMouseMove);
  listen(window, 'mouseup', onWindowMouseUp);
  listen(window, 'keydown', (e) => trackModifier(e, true));
  listen(window, 'keydown', onStatusAction, true);
  listen(window, 'mousedown', onStatusAction, true);
  listen(window, 'keyup', (e) => trackModifier(e, false));
  listen(window, 'blur', () => {
    trackModifier(null, false);
    onWindowMouseUp();
  });
  // The webview document going away (reload, editor moved to another window) keeps the last change: the state save
  // is debounced and would otherwise be dropped.
  listen(window, 'pagehide', () => saveGridState.flush());
  // A hidden panel keeps what the user typed: an open editor commits (as when it loses the focus).
  listen(document, 'visibilitychange', () => {
    if (document.visibilityState === 'hidden') closeCellBox('hidden', false);
  });
  listen(document, 'copy', onCopyEvent);
  // VS Code's context menu (also a click in the workbench) takes the focus out of the webview's frame, which drops it
  // to <body>: the grid / cell text box that had it is remembered, so that the menu's Copy copies from it and the
  // focus goes back to it when the frame gets the focus again or a key is pressed (onLostFocusKeyDown).
  listen(document, 'focusout', (/** @type {FocusEvent} */ e) => {
    if (G && !e.relatedTarget && (e.target === G.dom.scroller || e.target === G.cellBox?.el)) G.lostFocus = /** @type {HTMLElement} */ (e.target);
  });
  listen(document, 'focusin', () => {
    if (G) G.lostFocus = null;
  });
  listen(window, 'focus', () => restoreLostFocus());
  listen(document, 'keydown', onLostFocusKeyDown);
  listen(document, 'mousedown', (e) => {
    // A click anywhere but the cell text box closes it (the focus goes back to the grid unless the click focuses
    // something else, such as the name box). An editor commits ('blur'); the formula bar is part of the same edit.
    const box = G?.cellBox;
    if (G && box && !box.el.contains(/** @type {Node} */ (e.target)) && !(box.mode !== 'view' && G.dom.formula.contains(/** @type {Node} */ (e.target)))) closeCellBox(box.mode === 'view' ? 'close' : 'blur');
    const menu = G?.dom.menu;
    if (menu && !menu.contains(/** @type {Node} */ (e.target)) && e.target !== G?.dom.hiddenBtn && !G?.dom.hiddenBtn.contains(/** @type {Node} */ (e.target)) && !isMenuOwner(e.target)) closeMenu();
  });
  listen(root, 'keydown', onGridAppKeyDown);
  // Clicking the bars (their buttons, labels, empty space) keeps the keyboard focus where it is, so arrow keys go on
  // driving the grid like in Excel. The name box and the formula text still take focus (typing / selecting text).
  // Delegated from #app: mountGrid builds a new banner when the grid comes back after showNoSheets.
  listen(root, 'mousedown', (/** @type {MouseEvent} */ e) => {
    const target = /** @type {HTMLElement} */ (e.target);
    if (e.button === 0 && target.closest('.fv-banner, .fv-toolbar, .fv-formula-bar, .fv-tabbar, .fv-statusbar') && !target.closest('.fv-namebox, .fv-formula')) e.preventDefault();
    // A press elsewhere ends a text selection in the formula bar, like leaving Excel's formula bar (the grid's press
    // is default-prevented, which would keep it highlighted).
    const s = window.getSelection();
    if (s && !s.isCollapsed && !target.closest('.fv-formula') && G?.dom.formula.contains(s.anchorNode)) s.removeAllRanges();
  });

  // Tab arrows are updated on the next frame: showing them resizes the observed tab strip, which inside the
  // callback would trigger the browser's "ResizeObserver loop" error.
  let arrowsRaf = 0;
  const ro = new ResizeObserver(() => {
    if (!G) return;
    // The cell text box is placed for the old size.
    if (G.cellBox && (sc.clientWidth !== G.viewW || sc.clientHeight !== G.viewH)) closeCellBox('resize');
    G.viewW = sc.clientWidth;
    G.viewH = sc.clientHeight;
    fitToolbar();
    fitStatusMessage();
    scheduleRender();
    if (!arrowsRaf) {
      arrowsRaf = requestAnimationFrame(() => {
        arrowsRaf = 0;
        updateTabArrows();
      });
    }
  });
  ro.observe(sc);
  ro.observe(g.dom.tabStrip);
  onDispose(() => {
    ro.disconnect();
    if (arrowsRaf) cancelAnimationFrame(arrowsRaf);
  });

  // Theme switches change auto colours baked into diagonal-border images and the explicit colours adjusted for the
  // editor background (readableOnDark): rebuild the style table. VS Code switches a theme by replacing the
  // variables on <html> and the body classes, so both are observed and the cache key includes the background —
  // two dark (or two light) themes share the body class.
  let themeKey = gridThemeKey();
  const mo = new MutationObserver(() => {
    if (!G) return;
    const key = gridThemeKey();
    if (key === themeKey) return;
    themeKey = key;
    closeCellBox('theme'); // its colours come from the old theme
    G.dark = isDarkTheme();
    darkColorCache.clear();
    darkBgLuminance = -1;
    G.styleCache.clear();
    G.layoutVersion++;
    for (const p of Object.values(G.dom.panes)) clearPane(p);
    scheduleRender();
  });
  mo.observe(document.body, { attributes: true, attributeFilter: ['class'] });
  mo.observe(document.documentElement, { attributes: true, attributeFilter: ['style'] });
  onDispose(() => mo.disconnect());
}

function isDarkTheme() {
  const cl = document.body.classList;
  return cl.contains('vscode-dark') || (cl.contains('vscode-high-contrast') && !cl.contains('vscode-high-contrast-light'));
}

/** What the grid's theme-dependent caches depend on: dark or light, and the editor background. */
function gridThemeKey() {
  return `${isDarkTheme()}|${getComputedStyle(document.documentElement).getPropertyValue('--vscode-editor-background').trim()}`;
}

/**
 * Switches the visible sheet (also used for the first display and after invalidate).
 * @param {number} index
 * @param {boolean} [force]
 */
function activateSheet(index, force = false) {
  if (!G) return;
  if (index < 0 || index >= G.meta.sheets.length) return;
  if (index === G.sheet && !force) return;
  if (newSheet) newSheet.sheet = undefined; // the user went to another tab (onInvalidate sets it again)
  closeCellBox('sheetSwitch');
  hideTooltip();
  closeMenu();
  if (G.meta.sheets[index].state !== 'visible') G.revealed.add(index);
  G.sheet = index;
  const view = getView(index);
  applyLayout(view);
  setVirtualScroll(view, view.scrollTop, view.scrollLeft);
  G.dom.scroller.setAttribute('aria-rowcount', String(view.maxR));
  G.dom.scroller.setAttribute('aria-colcount', String(view.maxC));
  G.dom.scroller.setAttribute('aria-readonly', String(!isCellEditable()));
  G.selVersion++;
  computeHeaderSel(view);
  renderTabs();
  updateFormulaBar();
  updateStatusInfo();
  updateZoomLabel();
  scheduleStats();
  saveGridState();
  announceActive();
  scheduleRender();
}

/**
 * View state for a sheet, created on first use (restores persisted scroll/selection/zoom).
 * @param {number} index
 * @returns {SheetView}
 */
function getView(index) {
  const g = /** @type {GridState} */ (G);
  const existing = g.views.get(index);
  if (existing) return existing;
  const sm = g.meta.sheets[index];
  const saved = g.saved?.sheets?.[sheetKey(sm)] ?? g.saved?.sheets?.[sm.name];
  /** @type {SheetView} */
  const view = {
    index,
    meta: sm,
    zoom: clamp(Math.round(Number(saved?.z) || sm.zoom || 100), MIN_ZOOM, MAX_ZOOM),
    L: null,
    maxR: Math.max(MAX_ROWS, sm.rowCount),
    maxC: Math.max(MAX_COLS, sm.colCount),
    mergeIndex: buildMergeIndex(sm.merges),
    ext: { r: 0, c: 0 },
    sel: /** @type {Selection} */ (/** @type {unknown} */ (null)),
    scrollTop: Math.max(0, Number(saved?.st) || 0),
    renderY: undefined,
    scrollDir: 0,
    scrollLeft: Math.max(0, Number(saved?.sl) || 0),
    images: [],
  };
  view.sel = restoreSelection(view, saved?.sel) ?? initialSelection(view);
  // A restored selection beyond the used range keeps its cells inside the layout.
  for (const p of [view.sel.active, view.sel.anchor, view.sel.cursor]) {
    view.ext = { r: Math.max(view.ext.r, p.r), c: Math.max(view.ext.c, p.c) };
  }
  g.views.set(index, view);
  return view;
}

// ----- MODEL CACHE -----
// Rows live in the extension host. The grid asks for 256-row blocks (getRows) and keeps a bounded LRU of
// them. A block is requested at most once at a time (in-flight map), at most MAX_INFLIGHT requests are
// outstanding (visible blocks first, so fast scrolling only fetches what is still on screen), and replies
// whose reqId no longer matches the in-flight entry (cache invalidated, request timed out) are dropped.
// Copy of large selections uses "direct" requests that bypass the cache. Keyboard searches over rows that are not
// loaded (Ctrl+Arrow, Ctrl+A) ask the host to count non-empty cells instead (getStats "probes", countCells).

const rowCache = {
  /** @type {Map<number, (RowData | undefined)[]>} */
  blocks: new Map(),
  /** @type {Map<number, { reqId: number, sent: number }>} */
  inflight: new Map(),
  /** Blocks wanted by the current frame, most important first. @type {number[]} */
  wanted: [],
  /** @type {Map<number, { resolve: (msg: RowsMessage) => void, reject: (err: Error) => void }>} */
  direct: new Map(),
  /** getStats requests of countCells by reqId (ids from G.statsSeq, shared with the status bar). */
  /** @type {Map<number, { resolve: (count: number) => void, reject: (err: Error) => void }>} */
  probes: new Map(),
  reqSeq: 0,
  /** Replies to requests up to this id predate the current WorkbookMeta (style indexes may differ). */
  metaFloor: 0,
};

/**
 * The `sheetId` field of a request about a sheet: the host resolves the sheet by id when it is given (the position stays
 * for 0.1.2). Nothing for a host that sends no ids.
 * @param {number} sheet
 * @returns {{ sheetId?: SheetId }}
 */
function idField(sheet) {
  const id = G?.meta.sheets[sheet]?.id;
  return id === undefined ? {} : { sheetId: id };
}

/**
 * @param {number} sheet
 * @param {number} block
 */
function blockKey(sheet, block) {
  return sheet * 1_048_576 + block;
}

function resetRowCache() {
  rowCache.blocks.clear();
  rowCache.inflight.clear();
  rowCache.wanted = [];
  for (const pending of rowCache.direct.values()) pending.reject(new Error('The data changed while it was being read.'));
  rowCache.direct.clear();
  for (const pending of rowCache.probes.values()) pending.reject(new Error('The data changed while it was being read.'));
  rowCache.probes.clear();
}

/**
 * Row data: RowData, null = loaded and empty, undefined = not loaded yet.
 * @param {number} sheet
 * @param {number} r
 * @returns {RowData | null | undefined}
 */
function getRow(sheet, r) {
  const g = /** @type {GridState} */ (G);
  const sm = g.meta.sheets[sheet];
  if (!sm || r < 0 || r >= sm.rowCount) return null;
  const block = rowCache.blocks.get(blockKey(sheet, Math.floor(r / BLOCK_ROWS)));
  if (!block) return undefined;
  return block[r % BLOCK_ROWS] || null;
}

/**
 * Cell at (r, c) of the active sheet; undefined when its row is not loaded yet.
 * @param {SheetView} view
 * @param {number} r
 * @param {number} c
 * @returns {CellData | null | undefined}
 */
function cellAt(view, r, c) {
  const row = getRow(view.index, r);
  if (row === undefined) return undefined;
  return row ? findCell(row.cells, c) : null;
}

/** Sends getRows for wanted blocks that are neither cached nor in flight. */
function pumpRequests() {
  if (!G) return;
  const now = performance.now();
  for (const [key, inf] of rowCache.inflight) if (now - inf.sent > REQUEST_TIMEOUT_MS) rowCache.inflight.delete(key);
  for (const key of rowCache.wanted) {
    if (rowCache.inflight.size >= MAX_INFLIGHT) break;
    if (rowCache.blocks.has(key) || rowCache.inflight.has(key)) continue;
    const sheet = Math.floor(key / 1_048_576);
    const block = key % 1_048_576;
    const sm = G.meta.sheets[sheet];
    if (!sm) continue;
    const start = block * BLOCK_ROWS;
    const end = Math.min(start + BLOCK_ROWS, sm.rowCount);
    if (start >= end) continue;
    const reqId = ++rowCache.reqSeq;
    rowCache.inflight.set(key, { reqId, sent: now });
    post({ type: 'getRows', reqId, sheet, ...idField(sheet), start, end });
  }
}

/**
 * Records the blocks the current frame needs (priority order) and refreshes their LRU position.
 * @param {number[]} keys
 */
function setWantedBlocks(keys) {
  rowCache.wanted = keys;
  for (const key of keys) {
    const block = rowCache.blocks.get(key);
    if (block) {
      rowCache.blocks.delete(key);
      rowCache.blocks.set(key, block);
    }
  }
}

function evictBlocks() {
  if (rowCache.blocks.size <= MAX_CACHED_BLOCKS) return;
  const keep = new Set(rowCache.wanted);
  for (const key of rowCache.blocks.keys()) {
    if (rowCache.blocks.size <= MAX_CACHED_BLOCKS) break;
    if (!keep.has(key)) rowCache.blocks.delete(key);
  }
}

/**
 * Adds style-table entries discovered by the host. Indexes are stable for one WorkbookMeta, so entries that
 * are already known are kept (their cached rendering info stays valid).
 * @param {[number, CellStyle][]} entries
 */
function mergeStyles(entries) {
  if (!G || !Array.isArray(entries)) return;
  for (const entry of entries) {
    if (!Array.isArray(entry)) continue;
    const [index, style] = entry;
    if (!Number.isInteger(index) || index <= 0 || G.styles[index] !== undefined) continue;
    G.styles[index] = style || {};
    G.styleCache.delete(index);
  }
}

/** @param {RowsMessage} msg */
function onRows(msg) {
  if (!G) return;
  // Rows of an older document version, or of another sheet than the one asked for (the tab at that position changed),
  // are dropped (contract §2.7); the block is asked for again.
  if ((msg.version !== undefined && msg.version < G.version) || (msg.sheetId !== undefined && G.meta.sheets[msg.sheet]?.id !== undefined && msg.sheetId !== G.meta.sheets[msg.sheet].id)) {
    dropStaleRows(msg);
    return;
  }
  // Style entries are valid for the current meta even when the rows themselves arrive too late.
  if (msg.reqId > rowCache.metaFloor) mergeStyles(msg.styles);
  const direct = rowCache.direct.get(msg.reqId);
  if (direct) {
    rowCache.direct.delete(msg.reqId);
    direct.resolve(msg);
    return;
  }
  if (msg.c0 !== undefined) return; // column-limited rows (copy) never go into the render cache
  const key = blockKey(msg.sheet, Math.floor(msg.start / BLOCK_ROWS));
  const inflight = rowCache.inflight.get(key);
  if (!inflight || inflight.reqId !== msg.reqId) return; // stale reply
  rowCache.inflight.delete(key);
  /** @type {(RowData | undefined)[]} */
  const block = new Array(BLOCK_ROWS);
  for (const row of msg.rows) {
    const i = row.r - msg.start;
    if (i >= 0 && i < BLOCK_ROWS) block[i] = row;
  }
  rowCache.blocks.set(key, block);
  evictBlocks();
  if (foundCell) sayFound();
  G.dataVersion++;
  if (msg.sheet === G.sheet) {
    scheduleRender();
    const active = activeView().sel.active;
    if (active.r >= msg.start && active.r < msg.end) {
      updateFormulaBar();
      // Announced before its row was loaded: say it again with the text.
      if (G.dom.ariaCell.dataset.loaded === 'false') announceActive();
    }
    // A cell text box opened before its row was loaded gets its text now.
    const box = G.cellBox;
    if (box && !box.loaded && box.sheet === msg.sheet && box.r >= msg.start && box.r < msg.end) fillCellBox(box);
  }
  pumpRequests();
}

/** A rows reply that is not used: its request is forgotten, so the block is asked for again. @param {RowsMessage} msg */
function dropStaleRows(msg) {
  const key = blockKey(msg.sheet, Math.floor(msg.start / BLOCK_ROWS));
  if (rowCache.inflight.get(key)?.reqId === msg.reqId) rowCache.inflight.delete(key);
  const direct = rowCache.direct.get(msg.reqId);
  if (direct) {
    rowCache.direct.delete(msg.reqId);
    direct.reject(new Error('The data changed while it was being read.'));
  }
  scheduleRender();
  pumpRequests();
}

/**
 * A box opened before its row was loaded gets the cell's text now. The read-only box opens again (0.1.2); an editor only
 * takes the text while nothing was typed, and compares with the loaded text from now on.
 * @param {CellBox} box
 */
function fillCellBox(box) {
  const view = activeView();
  if (box.mode === 'view') {
    openCellBox(view, box.r, box.c);
    return;
  }
  const text = editStartText(view, box.r, box.c, cellAt(view, box.r, box.c));
  box.loaded = true;
  if (box.el.value === box.initialValue) box.el.value = text;
  box.initialValue = text;
  syncFormulaFromBox();
  relayoutCellBox();
}

/**
 * Reads rows [r0, r1] of a sheet for copy: cached blocks are used directly, the rest is fetched with
 * uncached getRows requests. With `cols` the fetched rows hold only the cells of columns cols.c0..cols.c1
 * (getRows c0 / c1): copying one column of a wide sheet does not convert (or transfer) all the others, and the
 * requests can then cover more rows each. Such rows are partial: they never go into the render cache.
 * @param {number} sheet
 * @param {number} r0
 * @param {number} r1
 * @param {{ c0: number, c1: number }} [cols]
 * @returns {Promise<Map<number, RowData>>}
 */
async function fetchRows(sheet, r0, r1, cols) {
  const g = /** @type {GridState} */ (G);
  const sm = g.meta.sheets[sheet];
  /** @type {Map<number, RowData>} */
  const rows = new Map();
  r1 = Math.min(r1, sm.rowCount - 1);
  // About DIRECT_CHUNK_ROWS full rows of cells per request (at most DIRECT_CHUNK_MAX_ROWS rows; the host caps 10,000).
  const chunkRows = cols
    ? clamp(Math.floor((DIRECT_CHUNK_ROWS * Math.max(sm.colCount, 1)) / (cols.c1 - cols.c0 + 1)), DIRECT_CHUNK_ROWS, DIRECT_CHUNK_MAX_ROWS)
    : DIRECT_CHUNK_ROWS;
  /** @type {[number, number][]} */
  const missing = [];
  for (let b = Math.floor(r0 / BLOCK_ROWS); b <= Math.floor(r1 / BLOCK_ROWS); b++) {
    const block = rowCache.blocks.get(blockKey(sheet, b));
    const start = Math.max(r0, b * BLOCK_ROWS);
    const end = Math.min(r1, b * BLOCK_ROWS + BLOCK_ROWS - 1);
    if (block) {
      for (let r = start; r <= end; r++) {
        const row = block[r % BLOCK_ROWS];
        if (row) rows.set(r, row);
      }
    } else if (missing.length && missing[missing.length - 1][1] === start - 1 && end + 1 - missing[missing.length - 1][0] <= chunkRows) {
      missing[missing.length - 1][1] = end;
    } else missing.push([start, end]);
  }
  for (const [start, end] of missing) {
    const reqId = ++rowCache.reqSeq;
    /** @type {RowsMessage} */
    const reply = await new Promise((resolve, reject) => {
      rowCache.direct.set(reqId, { resolve, reject });
      post(cols ? { type: 'getRows', reqId, sheet, ...idField(sheet), start, end: end + 1, c0: cols.c0, c1: cols.c1 } : { type: 'getRows', reqId, sheet, ...idField(sheet), start, end: end + 1 });
    });
    for (const row of reply.rows) if (row.r >= r0 && row.r <= r1) rows.set(row.r, row);
  }
  return rows;
}

/**
 * Non-empty cells in the ranges of a sheet, counted by the host (getStats: same notion of "empty" as the status bar
 * Count). Lets Ctrl+Arrow / Ctrl+A search rows that are not loaded without fetching them.
 * @param {number} sheet @param {Range[]} ranges
 * @returns {Promise<number>}
 */
function countCells(sheet, ranges) {
  const g = /** @type {GridState} */ (G);
  const reqId = ++g.statsSeq;
  return new Promise((resolve, reject) => {
    rowCache.probes.set(reqId, { resolve, reject });
    post({ type: 'getStats', reqId, sheet, ...idField(sheet), ranges });
  });
}

/** @param {InvalidateMessage} msg */
function onInvalidate(msg) {
  if (!G) return;
  // (0.2.2) This panel's own structural edit: what the user typed or asked for meanwhile stays (EDITING: own moves).
  const own = msg.meta && msg.editId !== undefined && ownMove?.editId === msg.editId ? ownMove.intent : null;
  if (!own) dropDoneText();
  const waits = newSheetWaits();
  const opened = own && newSheet?.editId === msg.editId ? newSheet : null;
  if (opened) newSheet = null;
  ownMove = null;
  const held = own && msg.meta ? holdCellBox(own, msg.meta) : null;
  if (!held) {
    const box = G.cellBox;
    const typed = !!box && box.mode !== 'view' && box.el.value !== box.initialValue;
    closeCellBox('invalidate');
    if (typed) setStatusMessage('The cells changed; the text you typed was not kept.', 'warn');
  }
  resetRowCache();
  hideTooltip();
  markCopied(null);
  if (msg.version !== undefined) G.version = Math.max(G.version, msg.version);
  if (!own) dropQueuedEdits();
  G.overlay.clear();
  findDataChanged();
  if (msg.editState) onEditState({ type: 'editState', state: msg.editState });
  if (msg.banner !== undefined) updateBanner(msg.banner ?? undefined);
  if (msg.meta) {
    // (0.2.2 S5) positions changed: a rename / drag / resize in progress, the filters and the pending rollbacks go
    cancelTabTools(own ? msg.meta : undefined);
    cancelResize();
    resetFilters();
    editRollback.clear();
    rowCache.metaFloor = rowCache.reqSeq;
    G.saved = snapshotState();
    const activeName = G.saved.activeSheet;
    const revealedNames = new Set(Array.isArray(G.saved.revealed) ? G.saved.revealed : []);
    const oldIds = new Set(G.meta.sheets.map((s) => s.id));
    G.meta = msg.meta;
    G.styles = msg.meta.styles.slice();
    G.styleCache.clear();
    G.defaultFontColor = normColor(msg.meta.styles[0]?.font?.color);
    G.views = new Map();
    G.revealed = new Set();
    msg.meta.sheets.forEach((s, i) => {
      if (revealedNames.has(sheetKey(s)) || revealedNames.has(s.name)) G?.revealed.add(i);
    });
    if (!msg.meta.sheets.length) {
      // No active sheet until worksheets come back: queued renders, stats and announcements stop.
      const banner = G.dom.banner?.isConnected ? G.dom.banner.querySelector('.fv-banner-text')?.textContent ?? undefined : undefined;
      G.sheet = -1;
      closeMenu();
      onWindowMouseUp();
      showNoSheets(banner);
      return;
    }
    // Worksheets again after the "no worksheets" page (or a file that opened without any): the grid comes back.
    if (!G.dom.scroller.isConnected) {
      mountGrid(root.querySelector('.fv-banner-text')?.textContent ?? undefined);
      if (document.activeElement === document.body) G.dom.scroller.focus({ preventScroll: true });
    }
    let index = msg.meta.sheets.findIndex((s) => sheetKey(s) === activeName || s.name === activeName);
    if (index < 0) {
      // The active sheet is gone: same position, else the workbook's active sheet (revealed when it is hidden, as on
      // first display); another hidden one only if revealed.
      index = clamp(G.sheet >= 0 ? G.sheet : msg.meta.activeSheet | 0, 0, msg.meta.sheets.length - 1);
      if (G.sheet < 0 && msg.meta.sheets[index].state === 'hidden') G.revealed.add(index);
      const visible = msg.meta.sheets.findIndex((s) => s.state === 'visible');
      if (msg.meta.sheets[index].state !== 'visible' && !G.revealed.has(index) && visible >= 0) index = visible;
    }
    // A sheet this panel added or duplicated opens, like in Excel: what is typed next belongs there. Not when the user
    // went on elsewhere meanwhile (EDITING: new sheet).
    if (opened && waits) {
      const added = msg.meta.sheets.findIndex((s) => !oldIds.has(s.id));
      if (added >= 0) index = added;
    }
    G.sheet = -1;
    activateSheet(index, true);
    if (own) {
      for (const m of [G.inFlightEdit, ...G.sendQueue]) if (m && m.type === 'edit') showIntentOverlay(m.intent);
      if (!movePending()) drawnPoint = false; // the view is up to date again
    }
    if (held) releaseCellBox(held);
    if (opened && waits) replayKeys(opened.keys);
    else if (opened?.keys.length) setStatusMessage('What you typed for the new sheet was not kept: you went on elsewhere before it opened.', 'warn');
    else if (own && waits) keepNewSheet();
  } else {
    G.dataVersion++;
    scheduleRender();
    updateFormulaBar();
    scheduleStats();
  }
}

// ----- LAYOUT -----

/**
 * Builds the prefix-sum layout of a sheet at its zoom.
 * @param {SheetView} view
 * @returns {Layout}
 */
function buildLayout(view) {
  const g = /** @type {GridState} */ (G);
  const sm = view.meta;
  const z = view.zoom / 100;
  let usedR = Math.max(1, sm.rowCount);
  let usedC = Math.max(1, sm.colCount);
  for (const m of sm.merges) {
    usedR = Math.max(usedR, m.r1 + 1);
    usedC = Math.max(usedC, m.c1 + 1);
  }
  for (const im of sm.images) {
    const to = im.to ?? im.from;
    usedR = Math.max(usedR, to.r + 1);
    usedC = Math.max(usedC, to.c + 1);
  }
  usedR = Math.max(usedR, sm.frozen.rows + 1, view.ext.r + 1);
  usedC = Math.max(usedC, sm.frozen.cols + 1, view.ext.c + 1);
  const nRows = Math.min(view.maxR, usedR + Math.ceil(PAD_ROWS / z));
  const nCols = Math.min(view.maxC, Math.max(usedC + Math.ceil(PAD_COLS / z), Math.ceil(26 / z)));

  const defH = Math.max(0, Math.round((sm.defaultRowHeight || 20) * z));
  const rowTop = new Float64Array(nRows + 1);
  rowTop.fill(defH, 1);
  for (const key in sm.rows) {
    const r = Number(key);
    if (!(r >= 0 && r < nRows)) continue;
    const info = sm.rows[r];
    rowTop[r + 1] = info.hidden ? 0 : info.h !== undefined && info.h !== null ? Math.max(0, Math.round(info.h * z)) : defH;
  }
  // (0.2.2) rows hidden by this panel's filter (FILTER)
  if (view.filterHidden) for (const [a, b] of view.filterHidden) for (let r = Math.max(0, a); r < Math.min(b, nRows); r++) rowTop[r + 1] = 0;
  for (let r = 1; r <= nRows; r++) rowTop[r] += rowTop[r - 1];

  const defW = Math.max(0, Math.round((sm.defaultColWidth || 64) * z));
  const colLeft = new Float64Array(nCols + 1);
  colLeft.fill(defW, 1);
  const colStyle = new Int32Array(nCols);
  let colStyleVisual = false;
  for (const key in sm.cols) {
    const c = Number(key);
    if (!(c >= 0 && c < nCols)) continue;
    const info = sm.cols[c];
    colLeft[c + 1] = info.hidden ? 0 : info.w !== undefined && info.w !== null ? Math.max(0, Math.round(info.w * z)) : defW;
    if (info.s) {
      colStyle[c] = info.s;
      if (styleInfoRaw(g.styles[info.s], z).visual) colStyleVisual = true;
    }
  }
  for (let c = 1; c <= nCols; c++) colLeft[c] += colLeft[c - 1];

  const fr = clamp(sm.frozen.rows | 0, 0, nRows - 1);
  const fc = clamp(sm.frozen.cols | 0, 0, nCols - 1);
  const digits = Math.max(3, String(nRows).length);
  const hdrH = Math.max(12, Math.round(20 * z));
  const hdrW = Math.max(20, Math.round((digits * 7 + 12) * z));
  const H = hdrH + rowTop[nRows];
  const Hc = Math.min(H, MAX_SCROLL_HEIGHT);
  return {
    z,
    nRows,
    nCols,
    rowTop,
    colLeft,
    fr,
    fc,
    hdrW,
    hdrH,
    A: hdrH + rowTop[fr],
    B: hdrW + colLeft[fc],
    W: hdrW + colLeft[nCols],
    H,
    Hc,
    scaled: H > Hc,
    colStyle,
    colStyleVisual,
    showGrid: sm.showGridLines !== false,
    rtl: !!sm.rightToLeft,
    hdrFont: Math.max(6, Math.round(11 * z * 10) / 10),
  };
}

/**
 * Largest index i in [0, n-1] with prefix[i] <= pos (binary search). Hidden (zero-size) entries share
 * the prefix value of the next visible one, so the visible entry is returned.
 * @param {Float64Array} prefix
 * @param {number} n
 * @param {number} pos
 */
function findIndex(prefix, n, pos) {
  if (pos <= 0) {
    let i = 0;
    while (i < n - 1 && prefix[i + 1] === 0) i++;
    return pos < 0 ? 0 : i;
  }
  if (pos >= prefix[n]) return n - 1;
  let lo = 0;
  let hi = n - 1;
  while (lo < hi) {
    const mid = (lo + hi + 1) >> 1;
    if (prefix[mid] <= pos) lo = mid;
    else hi = mid - 1;
  }
  return lo;
}

/** @param {Layout} L @param {number} r */
function rowHeight(L, r) {
  return L.rowTop[r + 1] - L.rowTop[r];
}

/** @param {Layout} L @param {number} c */
function colWidth(L, c) {
  return L.colLeft[c + 1] - L.colLeft[c];
}

/**
 * Next visible row from r in direction dir (±1); r itself when there is none.
 * @param {Layout} L @param {number} r @param {number} dir
 */
function stepRow(L, r, dir) {
  let x = r + dir;
  while (x >= 0 && x < L.nRows && rowHeight(L, x) === 0) x += dir;
  return x < 0 || x >= L.nRows ? r : x;
}

/** @param {Layout} L @param {number} c @param {number} dir */
function stepCol(L, c, dir) {
  let x = c + dir;
  while (x >= 0 && x < L.nCols && colWidth(L, x) === 0) x += dir;
  return x < 0 || x >= L.nCols ? c : x;
}

/** First visible row at or after r (or before, when none after). @param {Layout} L @param {number} r */
function visibleRow(L, r) {
  r = clamp(r, 0, L.nRows - 1);
  if (rowHeight(L, r) > 0) return r;
  const next = stepRow(L, r, 1);
  return next !== r ? next : stepRow(L, r, -1);
}

/** @param {Layout} L @param {number} c */
function visibleCol(L, c) {
  c = clamp(c, 0, L.nCols - 1);
  if (colWidth(L, c) > 0) return c;
  const next = stepCol(L, c, 1);
  return next !== c ? next : stepCol(L, c, -1);
}

/**
 * Buckets merges by 256-row blocks for O(1)-ish lookup.
 * @param {Range[]} merges
 */
function buildMergeIndex(merges) {
  /** @type {Map<number, number[]>} */
  const index = new Map();
  merges.forEach((m, i) => {
    for (let b = Math.floor(m.r0 / BLOCK_ROWS); b <= Math.floor(m.r1 / BLOCK_ROWS); b++) {
      const list = index.get(b);
      if (list) list.push(i);
      else index.set(b, [i]);
    }
  });
  return index;
}

/**
 * Index of the merge covering (r, c), or -1.
 * @param {SheetView} view @param {number} r @param {number} c
 */
function mergeAt(view, r, c) {
  if (!view.mergeIndex.size) return -1;
  const list = view.mergeIndex.get(Math.floor(r / BLOCK_ROWS));
  if (!list) return -1;
  const merges = view.meta.merges;
  for (const i of list) {
    const m = merges[i];
    if (r >= m.r0 && r <= m.r1 && c >= m.c0 && c <= m.c1) return i;
  }
  return -1;
}

/**
 * Indexes of merges that may intersect rows [r0, r1] (deduplicated).
 * @param {SheetView} view @param {number} r0 @param {number} r1
 */
function mergesInRows(view, r0, r1) {
  const merges = view.meta.merges;
  if (!merges.length) return [];
  const b0 = Math.floor(r0 / BLOCK_ROWS);
  const b1 = Math.floor(r1 / BLOCK_ROWS);
  if (b1 - b0 > merges.length) return merges.map((_, i) => i);
  /** @type {Set<number>} */
  const out = new Set();
  for (let b = b0; b <= b1; b++) {
    const list = view.mergeIndex.get(b);
    if (list) for (const i of list) out.add(i);
  }
  return [...out];
}

/** Top-left cell of the merge containing (r, c), or the cell itself. @param {SheetView} view @param {number} r @param {number} c */
function masterOf(view, r, c) {
  const mi = mergeAt(view, r, c);
  if (mi < 0) return { r, c };
  const m = view.meta.merges[mi];
  return { r: m.r0, c: m.c0 };
}

/** Area of the cell (its merge when merged). @param {SheetView} view @param {number} r @param {number} c @returns {Range} */
function cellArea(view, r, c) {
  const mi = mergeAt(view, r, c);
  if (mi < 0) return { r0: r, c0: c, r1: r, c1: c };
  const m = view.meta.merges[mi];
  return { r0: m.r0, c0: m.c0, r1: m.r1, c1: m.c1 };
}

/** Vertical scroll factor for very tall sheets (1 otherwise). @param {Layout} L */
function yScale(L) {
  if (!L.scaled || !G) return 1;
  const vh = G.viewH;
  return Math.max(1, (L.H - vh) / Math.max(1, L.Hc - vh));
}

/** Virtual (layout) scroll position of the scroller. */
function virtualScrollTop() {
  const g = /** @type {GridState} */ (G);
  const L = /** @type {Layout} */ (activeView().L);
  const st = g.dom.scroller.scrollTop;
  return L.scaled ? st * yScale(L) : st;
}

/**
 * Scrolls to a virtual position (undefined keeps an axis).
 * @param {SheetView} view
 * @param {number | undefined} top
 * @param {number | undefined} left
 */
function setVirtualScroll(view, top, left) {
  const g = /** @type {GridState} */ (G);
  const L = /** @type {Layout} */ (view.L);
  const sc = g.dom.scroller;
  if (top !== undefined) {
    const real = L.scaled ? top / yScale(L) : top;
    if (Math.abs(sc.scrollTop - real) >= 0.5) sc.scrollTop = real;
  }
  if (left !== undefined && Math.abs(sc.scrollLeft - left) >= 0.5) sc.scrollLeft = left;
}

/**
 * Extends the layout so that it reaches (r, c) with room to spare: navigating past the used range (arrow keys,
 * Ctrl+Arrow to the sheet end, name box, links) grows the scroll range like Excel's. The scroll position is kept.
 * @param {SheetView} view @param {number} r @param {number} c
 */
function growLayout(view, r, c) {
  const L = view.L;
  if (!G || !L) return;
  const growR = r >= L.nRows - GROW_MARGIN_ROWS && L.nRows < view.maxR;
  const growC = c >= L.nCols - GROW_MARGIN_COLS && L.nCols < view.maxC;
  if (!growR && !growC) return;
  view.ext = { r: Math.max(view.ext.r, Math.min(r, view.maxR - 1)), c: Math.max(view.ext.c, Math.min(c, view.maxC - 1)) };
  if (view.index !== G.sheet) {
    view.L = null; // rebuilt when the sheet is shown
    return;
  }
  const top = virtualScrollTop();
  const left = G.dom.scroller.scrollLeft;
  view.L = null;
  applyLayout(view);
  setVirtualScroll(view, top, left);
  G.selVersion++;
  scheduleRender();
}

/**
 * (Re)applies the active view's layout to the DOM: content size, bands, fonts, frozen lines; clears panes.
 * @param {SheetView} view
 */
function applyLayout(view) {
  const g = /** @type {GridState} */ (G);
  if (g.styleZoom !== view.zoom) {
    g.styleCache.clear();
    g.styleZoom = view.zoom;
  }
  if (!view.L || view.L.z !== view.zoom / 100) view.L = buildLayout(view);
  const L = view.L;
  g.layoutVersion++;
  const d = g.dom;
  const def = g.meta.defaultFont || { name: 'Calibri', size: 11 };
  d.content.style.cssText = `width:${L.W}px;height:${L.Hc}px;font-family:${fontFamilyCss(def.name || 'Calibri')};font-size:${ptToPx(def.size || 11, L.z)}px;`;
  d.scroller.style.setProperty('--fv-hdr-font', `${L.hdrFont}px`);
  d.scroller.classList.toggle('fv-nogrid', !L.showGrid);
  // Right-to-left sheets: the scroller (panes, borders, overflow, selection, scrollbar) is mirrored as a
  // whole and only glyph runs, images and rotated text are flipped back (see .fv-rtl in viewer.css).
  d.scroller.classList.toggle('fv-rtl', L.rtl);
  d.bandTop.style.cssText = `width:${L.W}px;height:${L.A}px;`;
  d.bandCorner.style.cssText = `width:${L.B}px;height:${L.A}px;`;
  d.bandLeft.style.cssText = `width:${L.B}px;height:${Math.max(0, L.Hc - L.A)}px;`;
  d.cornerBtn.style.cssText = `width:${L.hdrW}px;height:${L.hdrH}px;`;
  const P = d.panes;
  P.left.oy = L.A;
  P.main.oy = 0;
  P.main.base = 0;
  P.left.base = 0;
  P.main.el.style.top = '0px';
  P.left.el.style.top = '0px';
  for (const p of Object.values(P)) clearPane(p);
  // Frozen separators: [0] lives in the scrolling band, [1] in the corner band.
  d.frozenH[0].style.cssText = L.fr ? `top:${L.A - 1}px;left:0;width:${L.W}px;` : 'display:none';
  d.frozenH[1].style.cssText = L.fr ? `top:${L.A - 1}px;left:0;width:${L.B}px;` : 'display:none';
  d.frozenV[0].style.cssText = L.fc ? `left:${L.B - 1}px;top:0;height:${Math.max(0, L.Hc - L.A)}px;` : 'display:none';
  d.frozenV[1].style.cssText = L.fc ? `left:${L.B - 1}px;top:0;height:${L.A}px;` : 'display:none';
  view.images = computeImageRects(view, L);
}

/**
 * Content-coordinate rectangles of the sheet's images.
 * @param {SheetView} view @param {Layout} L
 */
function computeImageRects(view, L) {
  const out = [];
  for (const im of view.meta.images) {
    if (!im || !im.src || !im.from) continue;
    const fc = clamp(im.from.c, 0, L.nCols);
    const fr = clamp(im.from.r, 0, L.nRows);
    const x = L.hdrW + L.colLeft[fc] + (im.from.dx || 0) * L.z;
    const y = L.hdrH + L.rowTop[fr] + (im.from.dy || 0) * L.z;
    let w = 0;
    let hh = 0;
    if (im.to) {
      w = L.hdrW + L.colLeft[clamp(im.to.c, 0, L.nCols)] + (im.to.dx || 0) * L.z - x;
      hh = L.hdrH + L.rowTop[clamp(im.to.r, 0, L.nRows)] + (im.to.dy || 0) * L.z - y;
    }
    if ((w <= 0 || hh <= 0) && im.ext) {
      w = im.ext.w * L.z;
      hh = im.ext.h * L.z;
    }
    if (w > 0 && hh > 0) out.push({ x, y, w, h: hh, src: im.src });
  }
  return out;
}

// ----- RENDER -----

/** @param {HTMLElement} parent @param {string} [tag] */
function makeRecycler(parent, tag = 'div') {
  return /** @type {Recycler} */ ({ parent, tag, map: new Map(), pool: [], frame: 0 });
}

/** @param {Recycler} rc */
function rcBegin(rc) {
  rc.frame++;
}

/** Detached elements kept per recycler for reuse (measured: cheaper than keeping them attached but hidden). */
const RC_POOL_MAX = 400;

/**
 * Element for a key in this frame (reused when it already exists, else taken from the pool).
 * @param {Recycler} rc
 * @param {number | string} key
 * @returns {RcEl}
 */
function rcGet(rc, key) {
  let el = rc.map.get(key);
  if (el) {
    el._f = rc.frame;
    return el;
  }
  el = rc.pool.pop() || /** @type {RcEl} */ (document.createElement(rc.tag));
  el._f = rc.frame;
  el._dv = -1;
  el._css = undefined;
  el._cls = undefined;
  el._html = undefined;
  rc.map.set(key, el);
  rc.parent.appendChild(el);
  return el;
}

/** Detaches elements not used in this frame and pools them. @param {Recycler} rc */
function rcEnd(rc) {
  for (const [key, el] of rc.map) {
    if (el._f === rc.frame) continue;
    rc.map.delete(key);
    el.remove();
    if (rc.pool.length < RC_POOL_MAX) rc.pool.push(el);
  }
}

/** @param {Recycler} rc */
function rcClear(rc) {
  rc.frame++;
  rcEnd(rc);
}

/** @param {RcEl} el @param {string} css */
function setCss(el, css) {
  if (el._css !== css) {
    el._css = css;
    el.style.cssText = css;
  }
}

/** @param {RcEl} el @param {string} cls */
function setCls(el, cls) {
  if (el._cls !== cls) {
    el._cls = cls;
    el.className = cls;
  }
}

/** @param {RcEl} el @param {string} text */
function setText(el, text) {
  if (el._html !== text) {
    el._html = text;
    el.textContent = text;
  }
}

/** Trusted markup built by this file (all cell text is escaped). @param {RcEl} el @param {string} html */
function setHtml(el, html) {
  const key = '\u0001' + html;
  if (el._html !== key) {
    el._html = key;
    el.innerHTML = html;
  }
}

/** @param {string} name @returns {Pane} */
function makePane(name) {
  const el = h('div', { class: `fv-layer fv-layer-${name}` });
  const sub = (/** @type {string} */ cls) => {
    const s = h('div', { class: `fv-sub ${cls}` });
    el.appendChild(s);
    return s;
  };
  const gridEl = sub('fv-sub-grid');
  const cellsEl = sub('fv-sub-cells');
  const imgsEl = sub('fv-sub-imgs');
  const selEl = sub('fv-sub-sel');
  const hdrsEl = sub('fv-sub-hdrs');
  return {
    name,
    el,
    ox: 0,
    oy: 0,
    base: 0,
    grid: makeRecycler(gridEl),
    cells: makeRecycler(cellsEl),
    imgs: makeRecycler(imgsEl, 'img'),
    sel: makeRecycler(selEl),
    hdrs: makeRecycler(hdrsEl),
    sigCells: '',
    sigSel: '',
    sigHdr: '',
    sigImg: '',
  };
}

/** @param {Pane} p */
function clearPane(p) {
  rcClear(p.grid);
  rcClear(p.cells);
  rcClear(p.imgs);
  rcClear(p.sel);
  rcClear(p.hdrs);
  p.sigCells = p.sigSel = p.sigHdr = p.sigImg = '';
}

function scheduleRender() {
  if (!G || G.renderQueued) return;
  G.renderQueued = true;
  requestAnimationFrame(renderFrame);
}

function renderFrame() {
  if (!G) return;
  G.renderQueued = false;
  if (G.sheet < 0) return; // no worksheets (showNoSheets)
  try {
    render();
  } catch (err) {
    logError('Grid render failed', err);
  }
}

function onGridScroll() {
  if (!G) return;
  // Scrolling closes the cell text box (not the scroll event of the position it opened at).
  const box = G.cellBox;
  if (box && (Math.abs(G.dom.scroller.scrollTop - box.st) >= 1 || Math.abs(G.dom.scroller.scrollLeft - box.sl) >= 1)) closeCellBox('scroll');
  scheduleRender();
  hoverReset();
  saveGridState();
}

/** Renders the visible window of the active sheet into the four panes. */
function render() {
  const g = /** @type {GridState} */ (G);
  const view = activeView();
  const L = view.L;
  if (!L) return;
  const sc = g.dom.scroller;
  const st = sc.scrollTop;
  const sl = sc.scrollLeft;
  const vy = L.scaled ? st * yScale(L) : st;
  // Scroll direction, for the prefetch below (a big sheet loads its rows by window in the host: the next blocks are asked for early).
  const scrollDir = view.renderY === undefined || vy === view.renderY ? view.scrollDir : vy > view.renderY ? 1 : -1;
  view.scrollDir = scrollDir;
  view.renderY = vy;
  view.scrollTop = vy;
  view.scrollLeft = sl;
  const vw = g.viewW;
  const vh = g.viewH;
  const P = g.dom.panes;

  // Very tall sheets: main/left layers are shifted by the difference between virtual and real scroll.
  if (L.scaled) {
    const dyn = vy - st;
    const base = Math.floor(dyn / REBASE_PX) * REBASE_PX;
    for (const p of [P.main, P.left]) {
      if (p.base !== base) {
        p.base = base;
        p.oy = (p === P.left ? L.A : 0) + base;
        clearPane(p);
      }
      p.el.style.top = `${-(dyn - base)}px`;
    }
  }

  // Visible windows (layout indexes).
  const fr = L.fr;
  const fc = L.fc;
  const frEnd = fr > 0 ? Math.min(fr - 1, findIndex(L.rowTop, L.nRows, Math.max(0, vh - L.hdrH))) : -1;
  const fcEnd = fc > 0 ? Math.min(fc - 1, findIndex(L.colLeft, L.nCols, Math.max(0, vw - L.hdrW))) : -1;
  const y0 = L.rowTop[fr] + vy;
  const x0 = L.colLeft[fc] + sl;
  const r0 = Math.max(fr, findIndex(L.rowTop, L.nRows, y0 - OVERSCAN_Y));
  const r1 = Math.max(r0, findIndex(L.rowTop, L.nRows, y0 + Math.max(0, vh - L.A) + OVERSCAN_Y));
  const c0 = Math.max(fc, findIndex(L.colLeft, L.nCols, x0 - OVERSCAN_X));
  const c1 = Math.max(c0, findIndex(L.colLeft, L.nCols, x0 + Math.max(0, vw - L.B) + OVERSCAN_X));

  // Data: request the blocks of everything on screen first, then merge masters, the active row, prefetch.
  /** @type {number[]} */
  const keys = [];
  const rowCount = view.meta.rowCount;
  const want = (/** @type {number} */ r) => {
    if (r < 0 || r >= rowCount) return;
    const key = blockKey(view.index, Math.floor(r / BLOCK_ROWS));
    if (!keys.includes(key)) keys.push(key);
  };
  const visTop = findIndex(L.rowTop, L.nRows, y0);
  const visBot = findIndex(L.rowTop, L.nRows, y0 + Math.max(0, vh - L.A));
  for (let r = visTop; r <= visBot; r += BLOCK_ROWS) want(r);
  want(visBot);
  for (let r = 0; r <= frEnd; r += BLOCK_ROWS) want(r);
  if (frEnd >= 0) want(frEnd);
  want(r0);
  want(r1);
  for (const mi of mergesInRows(view, r0, r1)) want(view.meta.merges[mi].r0);
  for (const mi of frEnd >= 0 ? mergesInRows(view, 0, frEnd) : []) want(view.meta.merges[mi].r0);
  want(view.sel.active.r);
  want(r1 + BLOCK_ROWS);
  want(r0 - BLOCK_ROWS);
  // Prefetch (0.2.1): two blocks ahead in the direction of the scroll, asked for after everything above.
  if (scrollDir > 0) want(r1 + 2 * BLOCK_ROWS);
  else if (scrollDir < 0) want(r0 - 2 * BLOCK_ROWS);
  setWantedBlocks(keys);
  pumpRequests();

  // Clip regions (content coordinates) of each pane's visible area, for selection and images. They are
  // snapped outward to REGION_SNAP steps so that the overlays are not rebuilt on every scrolled pixel; what
  // lies beyond the viewport is off-screen or under the opaque header/frozen bands.
  const lo = (/** @type {number} */ v) => Math.floor(v / REGION_SNAP) * REGION_SNAP;
  const hi = (/** @type {number} */ v) => Math.ceil(v / REGION_SNAP) * REGION_SNAP;
  const regions = {
    corner: { x0: 0, y0: 0, x1: L.B, y1: L.A },
    top: { x0: lo(sl + L.B), y0: 0, x1: hi(sl + vw), y1: L.A },
    left: { x0: 0, y0: lo(vy + L.A), x1: L.B, y1: hi(vy + vh) },
    main: { x0: lo(sl + L.B), y0: lo(vy + L.A), x1: hi(sl + vw), y1: hi(vy + vh) },
  };

  renderPane(P.corner, view, 0, frEnd, 0, fcEnd, regions.corner);
  renderPane(P.top, view, 0, frEnd, c0, c1, regions.top);
  renderPane(P.left, view, r0, r1, 0, fcEnd, regions.left);
  renderPane(P.main, view, r0, r1, c0, c1, regions.main);
  renderHeaders(P.corner, L, fcEnd >= 0 ? [0, fcEnd] : null, frEnd >= 0 ? [0, frEnd] : null);
  renderHeaders(P.top, L, [c0, c1], null);
  renderHeaders(P.left, L, null, [r0, r1]);
}

/**
 * @param {Pane} p
 * @param {SheetView} view
 * @param {number} ra @param {number} rb @param {number} ca @param {number} cb
 * @param {{ x0: number, y0: number, x1: number, y1: number }} region
 */
function renderPane(p, view, ra, rb, ca, cb, region) {
  const g = /** @type {GridState} */ (G);
  const L = /** @type {Layout} */ (view.L);
  const win = `${ra},${rb},${ca},${cb},${g.layoutVersion}`;
  const cellSig = `${win},${g.dataVersion}`;
  if (p.sigCells !== cellSig) {
    p.sigCells = cellSig;
    renderPaneCells(p, view, L, ra, rb, ca, cb);
    renderPaneGrid(p, view, L, ra, rb, ca, cb);
  }
  const regionKey = `${Math.round(region.x0)},${Math.round(region.y0)},${Math.round(region.x1)},${Math.round(region.y1)}`;
  const selSig = `${win},${g.selVersion},${regionKey}`;
  if (p.sigSel !== selSig) {
    p.sigSel = selSig;
    renderPaneSelection(p, view, L, region);
  }
  if (view.images.length) {
    const imgSig = `${g.layoutVersion},${regionKey}`;
    if (p.sigImg !== imgSig) {
      p.sigImg = imgSig;
      renderPaneImages(p, view, L, region);
    }
  }
}

/**
 * Cells of rows [ra, rb] × cols [ca, cb] of one pane, plus overflow sources just outside the window and
 * merged areas intersecting it.
 * @param {Pane} p @param {SheetView} view @param {Layout} L
 * @param {number} ra @param {number} rb @param {number} ca @param {number} cb
 */
function renderPaneCells(p, view, L, ra, rb, ca, cb) {
  const rc = p.cells;
  rcBegin(rc);
  if (ra <= rb && ca <= cb) {
    const sm = view.meta;
    // Columns this pane owns (overflow sources outside the window must still belong to the pane).
    const ownC0 = p.name === 'main' || p.name === 'top' ? L.fc : 0;
    const ownC1 = p.name === 'main' || p.name === 'top' ? L.nCols - 1 : L.fc - 1;
    for (let r = ra; r <= rb; r++) {
      if (rowHeight(L, r) === 0) continue;
      const row = getRow(view.index, r);
      if (row === undefined) continue; // placeholder drawn by renderPaneGrid
      const pending = getRowOverlay(view.index, r);
      const cells = pending ? withOverlayCells(row ? row.cells : NO_CELLS, pending) : row ? row.cells : NO_CELLS;
      const rowS = rowStyleIndex(sm, r);
      let i = lowerBound(cells, ca);
      // Text overflowing into the window from the left (a formula returning "" blocks overflow, see overflowTarget).
      for (let j = i - 1, n = 0; j >= 0 && n < 64; j--, n++) {
        if (isEmptyCell(cells[j]) && !cells[j].f) continue;
        if (cells[j].c >= ownC0) renderCell(p, view, L, r, cells[j], cells, rowS);
        break;
      }
      const fillGaps = (rowS !== 0 && styleInfo(rowS).visual) || L.colStyleVisual;
      if (fillGaps) {
        for (let c = ca; c <= cb; c++) {
          if (i < cells.length && cells[i].c === c) renderCell(p, view, L, r, cells[i++], cells, rowS);
          else renderStyleOnly(p, view, L, r, c, cells, rowS);
        }
      } else {
        for (; i < cells.length && cells[i].c <= cb; i++) renderCell(p, view, L, r, cells[i], cells, rowS);
      }
      // Right-aligned / centred text overflowing into the window from the right.
      for (let j = lowerBound(cells, cb + 1), n = 0; j < cells.length && n < 64; j++, n++) {
        if (isEmptyCell(cells[j]) && !cells[j].f) continue;
        if (cells[j].c <= ownC1) renderCell(p, view, L, r, cells[j], cells, rowS);
        break;
      }
    }
    for (const mi of mergesInRows(view, ra, rb)) {
      const m = sm.merges[mi];
      if (m.c1 < ca || m.c0 > cb || m.r1 < ra || m.r0 > rb) continue;
      renderMerge(p, view, L, mi, m);
    }
  }
  rcEnd(rc);
}

/**
 * @param {Pane} p @param {SheetView} view @param {Layout} L @param {number} r
 * @param {CellData} cell @param {CellData[]} cells @param {number} rowS
 */
function renderCell(p, view, L, r, cell, cells, rowS) {
  const c = cell.c;
  if (c >= L.nCols || colWidth(L, c) === 0) return;
  if (view.mergeIndex.size && mergeAt(view, r, c) >= 0) return;
  const s = cell.s || 0;
  if (isEmptyCell(cell) && !cell.note && !styleInfo(s).visual) {
    // An explicitly unstyled cell inside a painted row/column band hides the band.
    if (!(rowS && styleInfo(rowS).visual) && !(L.colStyle[c] && styleInfo(L.colStyle[c]).visual)) return;
  }
  paintCell(p, view, L, r * MAX_COLS + c, null, r, c, cell, s, cells);
}

/**
 * Empty cell painted by its row/column default style.
 * @param {Pane} p @param {SheetView} view @param {Layout} L @param {number} r @param {number} c
 * @param {CellData[]} cells @param {number} rowS
 */
function renderStyleOnly(p, view, L, r, c, cells, rowS) {
  if (colWidth(L, c) === 0) return;
  const s = rowS || L.colStyle[c] || 0;
  if (!s || !styleInfo(s).visual) return;
  if (view.mergeIndex.size && mergeAt(view, r, c) >= 0) return;
  paintCell(p, view, L, r * MAX_COLS + c, null, r, c, null, s, cells);
}

/**
 * @param {Pane} p @param {SheetView} view @param {Layout} L @param {number} mi @param {Range} m
 */
function renderMerge(p, view, L, mi, m) {
  if (L.colLeft[Math.min(m.c1 + 1, L.nCols)] - L.colLeft[m.c0] <= 0) return;
  if (L.rowTop[Math.min(m.r1 + 1, L.nRows)] - L.rowTop[m.r0] <= 0) return;
  const row = getRow(view.index, m.r0);
  if (row === undefined) return;
  const cells = row ? row.cells : NO_CELLS;
  const cell = findCell(cells, m.c0);
  const s = cell ? cell.s || 0 : rowStyleIndex(view.meta, m.r0) || L.colStyle[m.c0] || 0;
  paintCell(p, view, L, 'm' + mi, m, m.r0, m.c0, cell, s, cells);
}

/**
 * Paints one cell or merged area: borders (cellBorders / mergeBorders), fill and font (style table), and the text —
 * fitted (numbers), repeated (fill alignment), shrunk, rotated, or spilling into empty neighbours (overflow).
 * @param {Pane} p @param {SheetView} view @param {Layout} L
 * @param {number | string} key
 * @param {Range | null} m
 * @param {number} r @param {number} c
 * @param {CellData | null} cell
 * @param {number} s
 * @param {CellData[]} rowCells
 */
function paintCell(p, view, L, key, m, r, c, cell, s, rowCells) {
  const g = /** @type {GridState} */ (G);
  const el = rcGet(p.cells, key);
  if (el._dv === g.dataVersion) {
    if (el._xk) for (const k of el._xk) rcGet(p.cells, k);
    return;
  }
  el._dv = g.dataVersion;

  const S = styleInfo(s);
  const rEnd = m ? Math.min(m.r1, L.nRows - 1) : r;
  const cEnd = m ? Math.min(m.c1, L.nCols - 1) : c;
  const x = L.hdrW + L.colLeft[c] - p.ox;
  const y = L.hdrH + L.rowTop[r] - p.oy;
  const w = L.colLeft[cEnd + 1] - L.colLeft[c];
  const hh = L.rowTop[rEnd + 1] - L.rowTop[r];
  const B = m ? mergeBorders(view, L, m, rEnd, cEnd, S, rowCells) : cellBorders(view, L, r, c, S, rowCells);
  const { left, top, extL, extT } = B;

  // Text. Numbers, dates, booleans and errors are values: never wrapped and never cut — they lose decimals
  // (General) or show ### like Excel.
  const over = getCellOverlay(view.index, r, c);
  const raw = over !== undefined ? over : (cell ? displayText(cell) : '');
  const value = over !== undefined ? false : !!cell && (cell.t === 'n' || cell.t === 'd' || cell.t === 'b' || cell.t === 'e');
  const wrap = S.wrap && !value;
  let text = !wrap && raw.includes('\n') ? oneLine(raw) : raw;
  /** @type {RichRun[] | null} */
  let rich = over === undefined && cell && cell.rt && cell.rt.length ? cell.rt : null;
  // Fitted values always fit their cell (no clipping check needed below).
  const fitted = !!text && value && !S.rot && !S.shrink && !rich;
  if (fitted && cell) text = fitNumber(cell, text, S, w);
  // Repeat-to-fill formats (accounting `_("$"* #,##0.00_)`, `@*-`) span the whole cell whatever its alignment (fillHtml);
  // a value that did not fit (### / rounded) is shown as such. Not with wrapping, rotation, shrinking or rich text.
  const fillFmt = cell && cell.fill && text === raw && !wrap && !S.rot && !S.shrink && !rich && S.h !== 'fill' ? cell.fill : null;
  // Right-to-left sheets mirror the scroller as a whole, but Excel lays a cell's text out as on a left-to-right sheet
  // (alignment, indent side, overflow direction): the layout below uses the mirrored alignment. ±90° and stacked text
  // are the exception — Excel mirrors their position with the sheet.
  const hText = cellAlign(S, cell);
  const hEff = L.rtl && S.rot !== 'vertical' && S.rot !== 90 && S.rot !== -90 ? mirrorAlign(hText) : hText;
  const indentL = hEff === 'left' || hEff === 'distributed' ? S.indent : 0;
  const indentR = hEff === 'right' || hEff === 'distributed' ? S.indent : 0;
  // Fill alignment repeats the content across the cell (as many whole copies as fit) and never overflows.
  if (S.h === 'fill' && text && !wrap && !S.rot) {
    const one = rich ? richTextWidth(rich, S) : measureText(S.font, text);
    const copies = one > 0 ? Math.floor((w - 4 - S.indent) / one) : 0;
    if (copies > 1) {
      text = text.repeat(copies);
      if (rich) rich = /** @type {RichRun[]} */ (Array(copies).fill(rich).flat());
    }
  }
  /** @type {Overflow | null} */
  let ov = null;
  if (!m && cell && text && !wrap && !S.shrink && !S.rot && S.h !== 'fill' && !fillFmt) {
    if (S.h === 'centerContinuous') ov = centerAcross(view, L, r, c, w, S, rowCells);
    if (!ov && cell.t === 's') ov = computeOverflow(view, L, r, c, w, text, S, hEff, rowCells, rich);
  }
  let shrink = 1;
  if (S.shrink && !wrap && text) {
    const tw = (rich ? richTextWidth(rich, S) : measureText(S.font, text)) + 4 + S.indent;
    if (tw > w && w > 0) shrink = Math.max(0.2, w / tw);
  }

  // Unpainted merged areas cover inner gridlines but leave their outer right/bottom gridline visible.
  const trimW = m && !S.hasFill && L.showGrid && !B.right && !B.rMixed ? 1 : 0;
  const trimH = m && !S.hasFill && L.showGrid && !B.bottom && !B.bMixed ? 1 : 0;
  let css = `left:${x - extL}px;top:${y - extT}px;width:${w + extL - trimW}px;height:${hh + extT - trimH}px;${S.css}`;
  if (m && !S.hasFill) css += 'background-color:var(--fv-cell-bg);';
  /** @type {string | undefined} */
  let fmtColor;
  if (cell && cell.t !== 'z' && !rich) {
    fmtColor = numFmtColor(g.styles[s]?.numFmt, cell);
    if (fmtColor) css += `color:${cellFontColor(fmtColor, S.hasFill) || 'var(--fv-cell-fg)'};`;
  }
  if (left) css += `border-left:${left.css};`;
  if (top) css += `border-top:${top.css};`;
  if (B.right) css += `border-right:${B.right.css};`;
  if (B.bottom) css += `border-bottom:${B.bottom.css};`;
  const pl = Math.max(0, 2 + extL - (left ? left.w : 0)) + indentL;
  const pt = Math.max(0, extT - (top ? top.w : 0));
  const pr = 2 + indentR;
  if (pl !== 2 || pr !== 2 || pt !== 0) css += `padding:${pt}px ${pr}px 0 ${pl}px;`;
  if (!ov && hEff === 'distributed') {
    // Every line is spread over the width (the last one too); a single word is centred.
    css += /\s/.test(text.trim()) ? 'text-align:justify;text-align-last:justify;' : 'text-align:center;';
  } else if (!ov && hEff !== 'left') css += `text-align:${hEff};`;
  if (shrink < 1) css += `font-size:${Math.max(1, Math.round(S.fontPx * shrink * 100) / 100)}px;`;

  let cls = 'fv-c' + S.vcls;
  if (wrap) cls += ' fv-wrap';
  if (ov) cls += ' fv-ovc';
  if (m) cls += ' fv-m';
  if (cell && cell.note) cls += ' fv-note';
  if (cell && cell.link) cls += ' fv-link';

  /** @type {string | null} */
  let html = null;
  if (text) {
    // Right-to-left: glyph runs sit in shrink-wrapped spans that flip back inside the mirrored scroller. Wrapped lines
    // inside a span are aligned by the unmirrored alignment (the span flips back as a whole).
    const spanCss = hEff !== hText ? ` style="text-align:${hText}"` : '';
    const glyphs = L.rtl ? (/** @type {string} */ s) => `<span class="fv-g"${spanCss}>${s}</span>` : (/** @type {string} */ s) => s;
    /** Text markup with the cell's (or, given hasFill, a background's) colours. @param {boolean} hasFill */
    const body = (hasFill) => {
      let t = rich ? richHtml(rich, hasFill, !wrap, shrink) : escapeHtml(text);
      if (S.va && !rich) t = `<span class="fv-va-${S.va === 'superscript' ? 'sup' : 'sub'}">${t}</span>`;
      return S.strikeIn ? `<span class="fv-strike">${t}</span>` : t;
    };
    if (fillFmt) {
      html = fillHtml(text, fillFmt, S, w - 4 - S.indent);
    } else if (ov) {
      html = overflowHtml(ov, w, hh, hEff, S, overflowLayers(ov, w, S, fmtColor, body, glyphs), extL - (left ? left.w : 0), extT - (top ? top.w : 0));
    } else if (S.rot) {
      const tw = S.rot === 'vertical' || Math.abs(S.rot) === 90 ? 0 : rich ? richTextWidth(rich, S) : measureText(S.font, text);
      html = rotatedHtml(S.rot, hEff, body(S.hasFill), L.rtl, tw, S.fontPx * 1.2);
    } else {
      // Text wider than a right-aligned / centred cell (blocked, merged, no room) keeps its end / middle visible:
      // the shrink-wrapped block overflows its flex container at the start side (text-align cannot do that).
      const clip = !fitted && !wrap && shrink === 1 && (hEff === 'right' || hEff === 'center') && !textFits(text, rich, S, w - 4 - S.indent);
      const inner = body(S.hasFill);
      if (clip) html = `<div class="fv-tx fv-clip" style="align-self:${hEff === 'right' ? 'flex-end' : 'center'}">${glyphs(inner)}</div>`;
      else if (rich || S.va || S.strikeIn || L.rtl) html = `<div class="fv-tx">${glyphs(inner)}</div>`;
    }
  }
  if (B.segs) html = (html ?? escapeHtml(text)) + B.segs;
  setCss(el, css);
  setCls(el, cls);
  if (html !== null) setHtml(el, html);
  else setText(el, text);

  // Gridlines are hidden under overflowing text (Excel): a cell-background mask BELOW every cell (z-index -1 in the
  // cells layer), so neighbours' fills and borders stay visible over it.
  if (ov && L.showGrid) {
    const mk = 'v' + key;
    const mask = rcGet(p.cells, mk);
    setCss(mask, `left:${x - ov.l}px;top:${y}px;width:${ov.l + w + ov.r - 1}px;height:${hh - 1}px;`);
    setCls(mask, 'fv-ovmask');
    setText(mask, ''); // a pooled element may still hold a former cell's text
    el._xk = [mk];
  } else el._xk = undefined;
}

/**
 * Effective horizontal alignment of a cell's text. General: numbers and dates right, booleans and errors centred,
 * text left (right when it starts with a right-to-left script) — rotated text right for downward (negative) angles
 * and 90°, stacked text centred (Excel).
 * @param {StyleInfo} S @param {CellData | null} cell
 * @returns {'left' | 'center' | 'right' | 'justify' | 'distributed'}
 */
function cellAlign(S, cell) {
  switch (S.h) {
    case 'fill':
      return 'left';
    case 'centerContinuous':
      return 'center';
    case undefined:
      if (S.rot && (!cell || cell.t === 's')) return S.rot === 'vertical' ? 'center' : S.rot === 90 || (S.rot < 0 && S.rot !== -90) ? 'right' : 'left';
      return generalAlign(cell);
    default:
      return S.h;
  }
}

/** Left ↔ right (layout inside the mirrored scroller of a right-to-left sheet). @param {ReturnType<typeof cellAlign>} h */
function mirrorAlign(h) {
  return h === 'left' ? 'right' : h === 'right' ? 'left' : h;
}

/** Single-line text fits `avail` px (cheap upper bound first, then the cached canvas measure). */
function textFits(/** @type {string} */ text, /** @type {RichRun[] | null} */ rich, /** @type {StyleInfo} */ S, /** @type {number} */ avail) {
  if (!rich && text.length * S.fontPx * 1.2 <= avail) return true;
  return (rich ? richTextWidth(rich, S) : measureText(S.font, text)) <= avail;
}

/** Excel's precedence of line styles on a shared edge, lowest first (measured in Excel 16; ties: right/lower cell). */
const BORDER_RANK = ['hair', 'dashDotDot', 'dashDot', 'dotted', 'dashed', 'thin', 'mediumDashDotDot', 'slantDashDot', 'mediumDashDot', 'mediumDashed', 'medium', 'thick', 'double'];

/**
 * @typedef {object} Borders
 * @property {Edge | null} left
 * @property {Edge | null} top
 * @property {Edge | null} right
 * @property {Edge | null} bottom
 * @property {number} extL   the box extends one pixel left, over the neighbour's gridline
 * @property {number} extT
 * @property {string} [segs] markup of per-cell border segments (merged areas whose sides are not uniform)
 * @property {boolean} [rMixed] the right side is drawn as segments
 * @property {boolean} [bMixed] the bottom side is drawn as segments
 */

/**
 * Borders a cell draws. A shared edge is drawn by exactly one of its two cells: Excel shows the heavier line
 * style (BORDER_RANK), on a tie the right/lower cell's left/top border. This also holds across the frozen-pane
 * edge, where the two cells live in different panes. Left/top edges (and fills, like Excel) extend one pixel over
 * the neighbour's gridline, except across the frozen-pane edge.
 * @param {SheetView} view @param {Layout} L @param {number} r @param {number} c @param {StyleInfo} S
 * @param {CellData[]} rowCells
 * @returns {Borders}
 */
function cellBorders(view, L, r, c, S, rowCells) {
  /** @type {Borders} */
  const b = { left: null, top: null, right: S.right, bottom: S.bottom, extL: 0, extT: 0 };
  if (S.left || S.hasFill) {
    const pc = stepCol(L, c, -1);
    const nb = pc !== c ? edgeAt(view, L, r, pc, 'right', rowCells) : null;
    if (S.left && !(nb && nb.rank > S.left.rank)) b.left = S.left;
    if (pc !== c && !(c >= L.fc && pc < L.fc) && (b.left || (S.hasFill && !nb))) b.extL = 1;
  }
  if (S.top || S.hasFill) {
    const pr = stepRow(L, r, -1);
    const nb = pr !== r ? edgeAt(view, L, pr, c, 'bottom', null) : null;
    if (S.top && !(nb && nb.rank > S.top.rank)) b.top = S.top;
    if (pr !== r && !(r >= L.fr && pr < L.fr) && (b.top || (S.hasFill && !nb))) b.extT = 1;
  }
  if (b.right) {
    const nc = stepCol(L, c, 1);
    const nb = nc !== c ? edgeAt(view, L, r, nc, 'left', rowCells) : null;
    if (nb && nb.rank >= b.right.rank) b.right = null;
  }
  if (b.bottom) {
    const nr = stepRow(L, r, 1);
    const nb = nr !== r ? edgeAt(view, L, nr, c, 'top', null) : null;
    if (nb && nb.rank >= b.bottom.rank) b.bottom = null;
  }
  return b;
}

/** Perimeter cells examined per side of a merged area (unexamined ones are assumed to match the side). */
const MERGE_SIDE_CELLS = 1024;

/**
 * Outer borders of a merged area. Excel draws them per cell along the perimeter — the top edge from the cells of
 * the first row, the right edge from the last column, and so on — so a box applied in Excel (each edge cell carries
 * its side) is closed, while a box stored on the master only (other generators) shows just the master's top and
 * left segments. A side whose segments agree is one CSS border; otherwise the segments (and, on an unfilled area,
 * the gridline where a segment has no border) are drawn as children of the area's box. Shared edges with the
 * neighbours resolve like cellBorders.
 * @param {SheetView} view @param {Layout} L @param {Range} m @param {number} rEnd @param {number} cEnd
 * @param {StyleInfo} S master style (fill) @param {CellData[]} rowCells cells of row m.r0
 * @returns {Borders}
 */
function mergeBorders(view, L, m, rEnd, cEnd, S, rowCells) {
  const { r0, c0 } = m;
  // Hidden rows/columns draw nothing: the sides come from the first/last VISIBLE row and column of the area.
  const rTop = rowHeight(L, r0) ? r0 : Math.min(rEnd, stepRow(L, r0, 1));
  const rBot = rowHeight(L, rEnd) ? rEnd : Math.max(r0, stepRow(L, rEnd, -1));
  const cLeft = colWidth(L, c0) ? c0 : Math.min(cEnd, stepCol(L, c0, 1));
  const cRight = colWidth(L, cEnd) ? cEnd : Math.max(c0, stepCol(L, cEnd, -1));
  const pr = stepRow(L, rTop, -1);
  const nr = stepRow(L, rBot, 1);
  const pc = stepCol(L, cLeft, -1);
  const nc = stepCol(L, cRight, 1);
  /** @type {Record<string, CellData[] | null>} */
  const rows = {};
  /** Cells of row r, null when the row is not loaded. @param {number} r */
  const rowOf = (r) => {
    if (r === r0) return rowCells;
    if (!(r in rows)) {
      const row = getRow(view.index, r);
      rows[r] = row === undefined ? null : row ? row.cells : NO_CELLS;
    }
    return rows[r];
  };
  /**
   * Segments of one side: [index, own edge (undefined = row not loaded)] after the shared-edge rule.
   * @param {'top' | 'right' | 'bottom' | 'left'} side
   */
  const side = (side) => {
    const vertical = side === 'left' || side === 'right';
    const [a, z] = vertical ? [r0, rEnd] : [c0, cEnd];
    /** @type {[number, Edge | null | undefined][]} */
    const segs = [];
    for (let i = a, n = 0; i <= z && n < MERGE_SIDE_CELLS; i++, n++) {
      if (vertical ? !rowHeight(L, i) : !colWidth(L, i)) continue;
      const r = vertical ? i : side === 'top' ? rTop : rBot;
      const c = vertical ? (side === 'left' ? cLeft : cRight) : i;
      const cells = rowOf(r);
      /** @type {Edge | null | undefined} */
      let e = cells ? edgeAt(view, L, r, c, side, cells) : undefined;
      if (e) {
        // The neighbour across this segment: who wins the shared edge?
        const [nr2, nc2, other, later] =
          side === 'top' ? [pr, c, 'bottom', true] : side === 'bottom' ? [nr, c, 'top', false] : side === 'left' ? [r, pc, 'right', true] : [r, nc, 'left', false];
        if (nr2 !== r || nc2 !== c) {
          const nCells = nr2 === r ? cells : rowOf(nr2);
          const nb = nCells ? edgeAt(view, L, nr2, nc2, /** @type {'top' | 'right' | 'bottom' | 'left'} */ (other), nCells) : null;
          if (nb && (later ? nb.rank > e.rank : nb.rank >= e.rank)) e = null;
        }
      }
      segs.push([i, e]);
    }
    let uniform = true;
    /** @type {Edge | null | undefined} */
    let first;
    for (const [, e] of segs) {
      if (e === undefined) continue;
      if (first === undefined) first = e;
      else if ((e ? e.css : '') !== (first ? first.css : '')) uniform = false;
    }
    return { segs, uniform, edge: first ?? null };
  };
  const sides = { top: side('top'), right: side('right'), bottom: side('bottom'), left: side('left') };
  /** @type {Borders} */
  const b = {
    left: sides.left.uniform ? sides.left.edge : null,
    top: sides.top.uniform ? sides.top.edge : null,
    right: sides.right.uniform ? sides.right.edge : null,
    bottom: sides.bottom.uniform ? sides.bottom.edge : null,
    extL: 0,
    extT: 0,
  };
  const leftMixed = !sides.left.uniform;
  const topMixed = !sides.top.uniform;
  if (pc !== cLeft && !(cLeft >= L.fc && pc < L.fc)) {
    const cells = rowOf(rTop);
    if (b.left || leftMixed || (S.hasFill && !(cells && edgeAt(view, L, rTop, pc, 'right', cells)))) b.extL = 1;
  }
  if (pr !== rTop && !(rTop >= L.fr && pr < L.fr)) {
    const above = rowOf(pr);
    if (b.top || topMixed || (S.hasFill && !(above && edgeAt(view, L, pr, cLeft, 'bottom', above)))) b.extT = 1;
  }
  b.rMixed = !sides.right.uniform;
  b.bMixed = !sides.bottom.uniform;
  if (leftMixed || topMixed || b.rMixed || b.bMixed) {
    // Children of the area's box are positioned against its padding box (inside the uniform CSS borders). Where a
    // segment has no border, an unfilled area shows the gridline (left/top: only when the box covers it).
    const ox = b.left ? b.left.w : 0;
    const oy = b.top ? b.top.w : 0;
    const gaps = L.showGrid && !S.hasFill;
    let out = '';
    /**
     * @param {string} pos @param {Edge | null | undefined} e @param {string} prop border-* property
     * @param {boolean} across horizontal segment @param {boolean} gl draw the gridline when there is no border
     */
    const seg = (pos, e, prop, across, gl) => {
      if (e) out += `<div class="fv-bseg" style="${pos}${across ? 'height' : 'width'}:${e.w}px;${prop}:${e.css}"></div>`;
      else if (gl) out += `<div class="fv-bseg fv-bseg-gl" style="${pos}${across ? 'height' : 'width'}:1px"></div>`;
    };
    const atX = (/** @type {number} */ i) => `left:${b.extL + L.colLeft[i] - L.colLeft[c0] - ox}px;width:${colWidth(L, i)}px;`;
    const atY = (/** @type {number} */ i) => `top:${b.extT + L.rowTop[i] - L.rowTop[r0] - oy}px;height:${rowHeight(L, i)}px;`;
    if (topMixed) for (const [i, e] of sides.top.segs) seg(`top:0;${atX(i)}`, e, 'border-top', true, gaps && !!b.extT);
    if (leftMixed) for (const [i, e] of sides.left.segs) seg(`left:0;${atY(i)}`, e, 'border-left', false, gaps && !!b.extL);
    if (b.bMixed) for (const [i, e] of sides.bottom.segs) seg(`bottom:0;${atX(i)}`, e, 'border-bottom', true, gaps);
    if (b.rMixed) for (const [i, e] of sides.right.segs) seg(`right:0;${atY(i)}`, e, 'border-right', false, gaps);
    b.segs = out;
  }
  return b;
}

/**
 * The border a cell draws on one side by its own style — merged areas are NOT resolved to their master (Excel draws
 * a merge's outer edges from its edge cells). null = none, undefined = the row is not loaded yet.
 * @param {SheetView} view @param {Layout} L @param {number} r @param {number} c
 * @param {'top' | 'right' | 'bottom' | 'left'} side @param {CellData[] | null} rowCells cells of row r, if at hand
 * @returns {Edge | null | undefined}
 */
function edgeAt(view, L, r, c, side, rowCells) {
  let cells = rowCells;
  if (!cells) {
    const row = getRow(view.index, r);
    if (row === undefined) return undefined;
    cells = row ? row.cells : NO_CELLS;
  }
  const cell = findCell(cells, c);
  const s = cell ? cell.s || 0 : rowStyleIndex(view.meta, r) || L.colStyle[c] || 0;
  return s ? styleInfo(s)[side] : null;
}

/**
 * Text spilling out of its cell: px into the empty neighbours on the left/right, `fills` = cell-relative x ranges
 * [x0, x1) of the source and the spanned neighbours that have a fill, `across` = Center Across Selection box.
 * @typedef {{ l: number, r: number, fills: [number, number][], across?: boolean }} Overflow
 */

/**
 * How far non-wrapped text spills into empty neighbours (Excel: until the next non-empty cell).
 * Text width is measured with a cached canvas context — no DOM measuring.
 * @param {SheetView} view @param {Layout} L @param {number} r @param {number} c @param {number} w
 * @param {string} text single-line display text @param {StyleInfo} S @param {string} hEff @param {CellData[]} rowCells
 * @param {RichRun[] | null} rich
 * @returns {Overflow | null}
 */
function computeOverflow(view, L, r, c, w, text, S, hEff, rowCells, rich) {
  if (hEff !== 'left' && hEff !== 'center' && hEff !== 'right') return null;
  // Cheap upper bound first (no glyph of a common font is wider than ~1.2em), then measure.
  if (!rich && text.length * S.fontPx * 1.2 + 4 + S.indent <= w) return null;
  const tw = (rich ? richTextWidth(rich, S) : measureText(S.font, text)) + 5 + S.indent;
  if (tw <= w) return null;
  const need = hEff === 'center' ? (tw - w) / 2 : tw - w;
  const lastOwn = c < L.fc ? L.fc - 1 : L.nCols - 1;
  const firstOwn = c < L.fc ? 0 : L.fc;
  /** @type {[number, number][]} */
  const fills = S.hasFill ? [[0, w]] : [];
  let right = 0;
  let leftExt = 0;
  if (hEff === 'left' || hEff === 'center') {
    for (let cc = c + 1, n = 0; cc <= lastOwn && right < need && n < 256; cc++, n++) {
      const cw = colWidth(L, cc);
      if (!cw) continue;
      if (!overflowTarget(view, L, r, cc, rowCells)) break;
      if (filledAt(view, L, r, cc, rowCells)) fills.push([w + right, w + right + cw]);
      right += cw;
    }
  }
  if (hEff === 'right' || hEff === 'center') {
    for (let cc = c - 1, n = 0; cc >= firstOwn && leftExt < need && n < 256; cc--, n++) {
      const cw = colWidth(L, cc);
      if (!cw) continue;
      if (!overflowTarget(view, L, r, cc, rowCells)) break;
      leftExt += cw;
      if (filledAt(view, L, r, cc, rowCells)) fills.push([-leftExt, -leftExt + cw]);
    }
  }
  if (!right && !leftExt) return null;
  return { l: leftExt, r: right, fills: mergeRanges(fills) };
}

/**
 * Center Across Selection: the text is centred over the cell and the following empty cells that carry the same
 * alignment (null when there are none — the cell then behaves like centred text).
 * @param {SheetView} view @param {Layout} L @param {number} r @param {number} c @param {number} w
 * @param {StyleInfo} S @param {CellData[]} rowCells
 * @returns {Overflow | null}
 */
function centerAcross(view, L, r, c, w, S, rowCells) {
  const lastOwn = c < L.fc ? L.fc - 1 : L.nCols - 1;
  /** @type {[number, number][]} */
  const fills = S.hasFill ? [[0, w]] : [];
  let right = 0;
  for (let cc = c + 1, n = 0; cc <= lastOwn && n < 256; cc++, n++) {
    const cw = colWidth(L, cc);
    if (!cw) continue;
    if (!overflowTarget(view, L, r, cc, rowCells)) break;
    const cell = findCell(rowCells, cc);
    const s = cell ? cell.s || 0 : rowStyleIndex(view.meta, r) || L.colStyle[cc] || 0;
    if (!s || styleInfo(s).h !== 'centerContinuous') break;
    if (styleInfo(s).hasFill) fills.push([w + right, w + right + cw]);
    right += cw;
  }
  return right ? { l: 0, r: right, fills: mergeRanges(fills), across: true } : null;
}

/** Empty, unmerged cell (a formula returning "" is not empty: it blocks overflow like in Excel). @param {SheetView} view @param {Layout} L @param {number} r @param {number} c @param {CellData[]} rowCells */
function overflowTarget(view, L, r, c, rowCells) {
  const cell = findCell(rowCells, c);
  if (cell && (!isEmptyCell(cell) || cell.f)) return false;
  return !(view.mergeIndex.size && mergeAt(view, r, c) >= 0);
}

/** Cell paints a fill of its own (or of its row/column). @param {SheetView} view @param {Layout} L @param {number} r @param {number} c @param {CellData[]} rowCells */
function filledAt(view, L, r, c, rowCells) {
  const cell = findCell(rowCells, c);
  const s = cell ? cell.s || 0 : rowStyleIndex(view.meta, r) || L.colStyle[c] || 0;
  return s !== 0 && styleInfo(s).hasFill;
}

/** Sorted union of [x0, x1) ranges. @param {[number, number][]} ranges @returns {[number, number][]} */
function mergeRanges(ranges) {
  ranges.sort((a, b) => a[0] - b[0]);
  /** @type {[number, number][]} */
  const out = [];
  for (const [a, b] of ranges) {
    const last = out[out.length - 1];
    if (last && a <= last[1]) last[1] = Math.max(last[1], b);
    else out.push([a, b]);
  }
  return out;
}

/**
 * Text layers of an overflow box. In dark themes the theme colours of unfilled cells (light automatic text,
 * lightened dark colours) would be unreadable over a light fill, and the workbook colours over the editor
 * background: when the spanned cells mix filled and unfilled ones, the text is drawn twice in the same place,
 * each copy clipped to the cells it suits (workbook colours over fills, theme colours elsewhere).
 * @param {Overflow} ov @param {number} w @param {StyleInfo} S @param {string | undefined} fmtColor number-format colour
 * @param {(hasFill: boolean) => string} body text markup for a background @param {(s: string) => string} glyphs
 * @returns {{ html: string, color?: string, clip?: [number, number][] }[]}
 */
function overflowLayers(ov, w, S, fmtColor, body, glyphs) {
  const g = /** @type {GridState} */ (G);
  const span = /** @type {[number, number]} */ ([-ov.l, w + ov.r]);
  const allFilled = ov.fills.length === 1 && ov.fills[0][0] <= span[0] && ov.fills[0][1] >= span[1];
  if (g.dark && ov.fills.length && !allFilled) {
    const color = fmtColor || S.fontColor;
    const onFill = cellFontColor(color, true);
    const offFill = cellFontColor(color, false) || 'var(--fv-cell-fg)';
    const plain = complementRanges(ov.fills);
    return [
      { html: glyphs(body(true)), color: onFill, clip: ov.fills },
      { html: glyphs(body(false)), color: offFill, clip: plain },
    ];
  }
  return [{ html: glyphs(body(S.hasFill)) }];
}

/** Complement of sorted, disjoint ranges over the whole line. @param {[number, number][]} ranges */
function complementRanges(ranges) {
  const E = 99999;
  /** @type {[number, number][]} */
  const out = [];
  let x = -E;
  for (const [a, b] of ranges) {
    if (a > x) out.push([x, a]);
    x = Math.max(x, b);
  }
  if (x < E) out.push([x, E]);
  return out;
}

/** clip-path keeping only the given x ranges of a box (vertically unbounded). @param {[number, number][]} ranges */
function clipXRanges(ranges) {
  const E = 99999;
  const pts = [];
  for (const [a, b] of ranges) pts.push(`${a}px ${-E}px`, `${b}px ${-E}px`, `${b}px ${E}px`, `${a}px ${E}px`, `${a}px ${-E}px`);
  return `polygon(evenodd,${pts.join(',')})`;
}

/**
 * Markup of overflowing text: an absolutely positioned box spanning the neighbours, positioned relative to the
 * cell's padding box, holding one or more text layers. Centred text is centred on the cell (on the whole box for
 * Center Across Selection); text longer than the box keeps its end (right) or middle (centre) visible because the
 * shrink-wrapped text block overflows its flex layer at the start side.
 * @param {Overflow} ov @param {number} w @param {number} hh
 * @param {string} hEff @param {StyleInfo} S
 * @param {{ html: string, color?: string, clip?: [number, number][] }[]} layers clip ranges are cell-relative
 * @param {number} dx offset of the cell's padding box from its left edge @param {number} dy
 */
function overflowHtml(ov, w, hh, hEff, S, layers, dx, dy) {
  const total = ov.l + w + ov.r;
  let iw = total;
  let ml = 0;
  if (hEff === 'center' && !ov.across) {
    const half = Math.max(ov.l, ov.r);
    iw = w + 2 * half;
    ml = ov.l - half;
  }
  const pad = hEff === 'left' ? `padding-left:${2 + S.indent}px;` : hEff === 'right' ? `padding-right:${2 + S.indent}px;` : '';
  const self = hEff === 'right' ? 'flex-end' : hEff === 'center' ? 'center' : 'flex-start';
  const box = `left:${ml}px;width:${iw}px;${pad}`;
  const shift = ov.l - ml; // cell-relative x -> layer x
  let out = '';
  for (const layer of layers) {
    const clip = layer.clip ? `clip-path:${clipXRanges(layer.clip.map(([a, b]) => [a + shift, b + shift]))};` : '';
    const color = layer.color ? `color:${layer.color};` : '';
    out += `<div class="fv-ovi" style="${box}${color}${clip}"><div class="fv-tx fv-clip" style="align-self:${self}">${layer.html}</div></div>`;
  }
  return `<div class="fv-ov" style="left:${dx - ov.l}px;top:${dy}px;width:${total}px;height:${hh}px">${out}</div>`;
}

/**
 * Rotated / stacked text. Angles other than ±90° lay out the rotated text's bounding box (tw × lh rotated) in the
 * cell like any text block, so the rotated line stays inside it (Excel). On mirrored (right-to-left) sheets the
 * text flips back so glyphs stay readable; like in Excel, ±90° text keeps its reading direction and other angles
 * are mirrored (30° descends to the right).
 * @param {number | 'vertical'} rot @param {string} hEff @param {string} inner @param {boolean} rtl
 * @param {number} tw single-line text width @param {number} lh line height
 */
function rotatedHtml(rot, hEff, inner, rtl, tw, lh) {
  const self = hEff === 'center' || hEff === 'justify' || hEff === 'distributed' ? 'center' : hEff === 'right' ? 'flex-end' : 'flex-start';
  if (rot === 'vertical') return `<div class="fv-tx fv-stack" style="align-self:${self}">${inner}</div>`;
  if (rot === 90) return `<div class="fv-tx fv-r90" style="align-self:${self}">${inner}</div>`;
  if (rot === -90) return `<div class="fv-tx fv-r-90" style="align-self:${self}">${inner}</div>`;
  const a = (Math.abs(rot) * Math.PI) / 180;
  const bw = Math.ceil(tw * Math.cos(a) + lh * Math.sin(a));
  const bh = Math.ceil(tw * Math.sin(a) + lh * Math.cos(a));
  return (
    `<div class="fv-tx fv-rotw" style="align-self:${self};width:${bw}px;height:${bh}px">` +
    `<div class="fv-rot" style="transform:translate(-50%,-50%) ${rtl ? `scaleX(-1) rotate(${rot}deg)` : `rotate(${-rot}deg)`}">${inner}</div></div>`
  );
}

/**
 * Glyph sets of formatted numbers: plain ones (digits, separators, minus, spaces) and all of them (plus sign, percent,
 * parentheses, exponent, time / fraction separators). The set's widest glyph times the length bounds a number's
 * width without measuring the text (most cells hold plain numbers, bounded by the digit width).
 */
const DIGIT_CHARS = '0123456789.,- \u00a0';
const NUMBER_CHARS = DIGIT_CHARS + ':%+()Ee/';
const DIGIT_TEXT_RE = /^[\d.,\- \u00a0]*$/;
const NUMBER_TEXT_RE = /^[\d\s.,:%+\-()E/]*$/i;

/** Widest glyph of DIGIT_CHARS / NUMBER_CHARS per canvas font. @type {Map<string, number>[]} */
const maxCharCaches = [new Map(), new Map()];

/** Width of the widest glyph of a set (0 = DIGIT_CHARS, 1 = NUMBER_CHARS) in a canvas font, cached per font. */
function maxCharWidth(/** @type {string} */ font, /** @type {0 | 1} */ set) {
  const cache = maxCharCaches[set];
  let w = cache.get(font);
  if (w === undefined) {
    w = 0;
    for (const ch of set ? NUMBER_CHARS : DIGIT_CHARS) w = Math.max(w, measureText(font, ch));
    if (cache.size > 500) cache.clear();
    cache.set(font, w);
  }
  return w;
}

/**
 * Display text of a value (number, date, boolean, error) that fits the cell width, like Excel: General-format
 * numbers are rounded to fewer decimals, then shown in scientific notation; anything else that does not fit
 * becomes '###…'. Measured with the cached canvas only when a safe upper bound (the font's widest number glyph
 * times the length) says the text might not fit.
 * @param {CellData} cell @param {string} text @param {StyleInfo} S @param {number} w cell width
 */
function fitNumber(cell, text, S, w) {
  const avail = w - 4 - S.indent;
  const charW = DIGIT_TEXT_RE.test(text) ? maxCharWidth(S.font, 0) : NUMBER_TEXT_RE.test(text) ? maxCharWidth(S.font, 1) : S.fontPx * 1.25;
  if (text.length * charW <= avail) return text;
  if (avail <= 0) return '';
  const fits = (/** @type {string} */ s) => measureText(S.font, s) <= avail;
  if (fits(text)) return text;
  const g = /** @type {GridState} */ (G);
  const style = g.styles[cell.s || 0];
  const general = !style || !style.numFmt || style.numFmt === 'General';
  if (general && cell.t === 'n' && typeof cell.v === 'number' && Number.isFinite(cell.v)) {
    const v = cell.v;
    const intDigits = Math.abs(v) >= 1 ? Math.floor(Math.log10(Math.abs(v))) + 1 : 1;
    if (intDigits <= 11) {
      for (let d = Math.min(10, Math.max(0, 11 - intDigits)); d >= 0; d--) {
        const s = formatGeneral(Number(v.toFixed(d)));
        if (fits(s)) return s;
      }
    }
    for (let k = 5; k >= 0; k--) {
      const s = v
        .toExponential(k)
        .replace(/\.?0+e/, 'e')
        .replace(/e([+-])(\d)$/, 'e$10$2')
        .toUpperCase();
      if (fits(s)) return s;
    }
  }
  const hash = measureText(S.font, '#');
  return '#'.repeat(Math.max(1, Math.floor(avail / Math.max(1, hash))));
}

/**
 * A value whose number format repeats a character to fill the cell (CellData.fill), laid out like Excel: the text
 * before the fill at the left edge, the text after it at the right edge, as many whole copies of the fill character
 * as fit in between. '_x' paddings (spaces in the text) become invisible copies of x, so they are exactly as wide as
 * x (`_)` lines positive numbers up with the ')' of negative ones).
 * @param {string} text CellData.w @param {FillLayout} fill @param {StyleInfo} S @param {number} avail content width (px)
 */
function fillHtml(text, fill, S, avail) {
  const at = clamp(fill.at, 0, text.length);
  const pads = Array.isArray(fill.pads) ? fill.pads.filter((p) => Array.isArray(p) && text[p[0]] === ' ' && typeof p[1] === 'string' && p[1]) : [];
  let shown = '';
  /** Markup of text[from, to) with its paddings. @param {number} from @param {number} to */
  const part = (from, to) => {
    let out = '';
    let i = from;
    for (const [p, ch] of pads) {
      if (p < from || p >= to) continue;
      out += escapeHtml(text.slice(i, p)) + `<span class="fv-pad">${escapeHtml(ch)}</span>`;
      shown += text.slice(i, p) + ch;
      i = p + 1;
    }
    shown += text.slice(i, to);
    return out + escapeHtml(text.slice(i, to));
  };
  const before = part(0, at);
  const after = part(at, text.length);
  const ch = typeof fill.char === 'string' && fill.char ? fill.char : ' ';
  const room = avail - measureText(S.font, shown);
  const one = ch === ' ' ? 0 : measureText(S.font, ch);
  const copies = one > 0 && room > 0 ? Math.min(2000, Math.floor(room / one)) : 0;
  return `<div class="fv-tx fv-fill"><span>${before}</span><span class="fv-fillc">${escapeHtml(ch.repeat(copies))}</span><span>${after}</span></div>`;
}

/** Line breaks → spaces (non-wrapped cells show their text on one line). @param {string} s */
function oneLine(s) {
  return s.replace(/\r\n|[\r\n]/g, ' ');
}

/**
 * Width of rich text, each run measured with its own font layered over the cell font.
 * @param {RichRun[]} runs @param {StyleInfo} S
 */
function richTextWidth(runs, S) {
  const g = /** @type {GridState} */ (G);
  const z = g.styleZoom / 100;
  let w = 0;
  for (const run of runs) {
    const f = run.font;
    let font = S.font;
    if (f && (f.name || f.size || f.bold !== undefined || f.italic !== undefined || f.vertAlign)) {
      const italic = f.italic ?? S.italic;
      const bold = f.bold ?? S.bold;
      let px = f.size ? ptToPx(f.size, z) : S.fontPx;
      if (f.vertAlign) px *= 0.75;
      font = `${italic ? 'italic ' : ''}${bold ? 'bold ' : ''}${px}px ${f.name ? fontFamilyCss(f.name) : S.family}`;
    }
    w += measureText(font, oneLine(run.text || ''));
  }
  return w;
}

/**
 * @param {RichRun[]} runs @param {boolean} hasFill @param {boolean} [singleLine] line breaks shown as spaces
 * @param {number} [scale] shrink-to-fit factor for runs with their own size
 */
function richHtml(runs, hasFill, singleLine = false, scale = 1) {
  const g = /** @type {GridState} */ (G);
  const z = g.styleZoom / 100;
  let out = '';
  for (const run of runs) {
    const f = run.font;
    let css = '';
    if (f) {
      if (f.name) css += `font-family:${fontFamilyCss(f.name)};`;
      // Super/subscript runs are 3/4 of their own size (of the cell's when they have none).
      const px = f.size ? Math.round(ptToPx(f.size, z) * scale * (f.vertAlign ? 0.75 : 1) * 100) / 100 : 0;
      if (px) css += `font-size:${px}px;`;
      else if (f.vertAlign) css += 'font-size:0.75em;';
      if (f.bold) css += 'font-weight:700;';
      else if (f.bold === false) css += 'font-weight:400;';
      if (f.italic) css += 'font-style:italic;';
      else if (f.italic === false) css += 'font-style:normal;';
      css += textDecorationCss(f);
      if (f.color) {
        const color = cellFontColor(f.color, hasFill);
        css += color ? `color:${color};` : 'color:var(--fv-cell-fg);';
      }
      if (f.vertAlign === 'superscript') css += 'vertical-align:super;';
      else if (f.vertAlign === 'subscript') css += 'vertical-align:sub;';
    }
    let t = escapeHtml(singleLine ? oneLine(run.text || '') : run.text);
    if (f && strikeInside(f)) t = `<span class="fv-strike">${t}</span>`;
    out += css ? `<span style="${escapeHtml(css)}">${t}</span>` : t;
  }
  return out;
}

/**
 * Gridlines and "loading" placeholders for unloaded rows of one pane.
 * @param {Pane} p @param {SheetView} view @param {Layout} L
 * @param {number} ra @param {number} rb @param {number} ca @param {number} cb
 */
function renderPaneGrid(p, view, L, ra, rb, ca, cb) {
  const rc = p.grid;
  rcBegin(rc);
  if (ra <= rb && ca <= cb) {
    const x0 = L.hdrW + L.colLeft[ca] - p.ox;
    const x1 = L.hdrW + L.colLeft[cb + 1] - p.ox;
    if (L.showGrid) {
      // Line lengths are snapped to row/column chunks so that scrolling does not restyle every line; the
      // overhang lies outside the viewport or under the opaque bands (which clip their own panes).
      const gx0 = L.hdrW + L.colLeft[Math.floor(ca / GRID_SNAP_COLS) * GRID_SNAP_COLS] - p.ox;
      const gx1 = L.hdrW + L.colLeft[Math.min(L.nCols, Math.ceil((cb + 1) / GRID_SNAP_COLS) * GRID_SNAP_COLS)] - p.ox;
      const gy0 = L.hdrH + L.rowTop[Math.floor(ra / GRID_SNAP_ROWS) * GRID_SNAP_ROWS] - p.oy;
      const gy1 = L.hdrH + L.rowTop[Math.min(L.nRows, Math.ceil((rb + 1) / GRID_SNAP_ROWS) * GRID_SNAP_ROWS)] - p.oy;
      for (let r = ra; r <= rb; r++) {
        if (!rowHeight(L, r)) continue;
        const el = rcGet(rc, 'h' + r);
        setCss(el, `left:${gx0}px;top:${L.hdrH + L.rowTop[r + 1] - 1 - p.oy}px;width:${gx1 - gx0}px;height:1px;`);
        setCls(el, 'fv-gl');
      }
      for (let c = ca; c <= cb; c++) {
        if (!colWidth(L, c)) continue;
        const el = rcGet(rc, 'v' + c);
        setCss(el, `left:${L.hdrW + L.colLeft[c + 1] - 1 - p.ox}px;top:${gy0}px;width:1px;height:${gy1 - gy0}px;`);
        setCls(el, 'fv-gl');
      }
    }
    let seg = -1;
    for (let r = ra; r <= rb + 1; r++) {
      const loading = r <= rb && getRow(view.index, r) === undefined;
      if (loading && seg < 0) seg = r;
      else if (!loading && seg >= 0) {
        const el = rcGet(rc, 'L' + seg);
        setCss(el, `left:${x0}px;top:${L.hdrH + L.rowTop[seg] - p.oy}px;width:${x1 - x0}px;height:${L.rowTop[r] - L.rowTop[seg]}px;`);
        setCls(el, 'fv-loading-rows');
        seg = -1;
      }
    }
  }
  rcEnd(rc);
}

/**
 * Column/row headers of a pane.
 * @param {Pane} p @param {Layout} L
 * @param {[number, number] | null} cols @param {[number, number] | null} rows
 */
function renderHeaders(p, L, cols, rows) {
  const g = /** @type {GridState} */ (G);
  const sig = `${cols},${rows},${g.layoutVersion},${g.selVersion}`;
  if (p.sigHdr === sig) return;
  p.sigHdr = sig;
  const rc = p.hdrs;
  const view = activeView();
  rcBegin(rc);
  if (cols) {
    for (let c = cols[0]; c <= cols[1]; c++) {
      const w = colWidth(L, c);
      if (!w) continue;
      const el = rcGet(rc, 'c' + c);
      setCss(el, `left:${L.hdrW + L.colLeft[c] - p.ox}px;top:${-p.oy}px;width:${w}px;height:${L.hdrH}px;`);
      setCls(el, 'fv-ch' + headerClass(g.hdrSel.cols, c) + (columnFilter(view, c) ? ' fv-filtered' : ''));
      if (L.rtl) setHtml(el, `<span class="fv-g">${colName(c)}</span>`);
      else setText(el, colName(c));
    }
  }
  if (rows) {
    for (let r = rows[0]; r <= rows[1]; r++) {
      const hh = rowHeight(L, r);
      if (!hh) continue;
      const el = rcGet(rc, 'r' + r);
      setCss(el, `left:${-p.ox}px;top:${L.hdrH + L.rowTop[r] - p.oy}px;width:${L.hdrW}px;height:${hh}px;`);
      setCls(el, 'fv-rh' + headerClass(g.hdrSel.rows, r));
      if (L.rtl) setHtml(el, `<span class="fv-g">${r + 1}</span>`);
      else setText(el, String(r + 1));
    }
  }
  rcEnd(rc);
}

/** @param {[number, number, boolean][]} spans @param {number} i */
function headerClass(spans, i) {
  let cls = '';
  for (const [a, b, full] of spans) {
    if (i < a || i > b) continue;
    if (full) return ' fv-hfull';
    cls = ' fv-hsel';
  }
  return cls;
}

/** Row/column spans of the selection for header highlighting. @param {SheetView} view */
function computeHeaderSel(view) {
  const g = /** @type {GridState} */ (G);
  /** @type {[number, number, boolean][]} */
  const rows = [];
  /** @type {[number, number, boolean][]} */
  const cols = [];
  for (const rg of view.sel.ranges) {
    rows.push([rg.r0, rg.r1, isFullRows(view, rg)]);
    cols.push([rg.c0, rg.c1, isFullCols(view, rg)]);
  }
  g.hdrSel = { rows, cols };
}

/**
 * Selection overlay of one pane: translucent fill (the active cell stays clear), a 2px border around a
 * single range, and the active-cell outline.
 * @param {Pane} p @param {SheetView} view @param {Layout} L
 * @param {{ x0: number, y0: number, x1: number, y1: number }} region
 */
function renderPaneSelection(p, view, L, region) {
  const rc = p.sel;
  rcBegin(rc);
  const sel = view.sel;
  const act = rangeRect(L, cellArea(view, sel.active.r, sel.active.c));
  const last = sel.ranges.length - 1;
  let k = 0;
  sel.ranges.forEach((rg, i) => {
    const rr = rangeRect(L, rg);
    if (!rr) return;
    const pieces = i === last && act ? subtractRect(rr, act) : [rr];
    for (const piece of pieces) drawSelRect(p, rc, 'f' + k++, piece, region, 'fv-sel-fill', false);
    if (last === 0 && act && !(rr.x0 === act.x0 && rr.x1 === act.x1 && rr.y0 === act.y0 && rr.y1 === act.y1)) {
      drawSelRect(p, rc, 'b', rr, region, 'fv-sel-border', true);
    }
  });
  if (act) {
    const single = last === 0 && sel.ranges[0] && sameRect(rangeRect(L, sel.ranges[0]), act);
    drawSelRect(p, rc, 'a', act, region, single ? 'fv-sel-border' : 'fv-sel-active', true);
  }
  if (G?.copied?.view === view) {
    // Dashes in the cell colour over a solid line: they show on the selection border too.
    G.copied.ranges.forEach((rg, i) => {
      const rr = rangeRect(L, rg);
      if (!rr) return;
      drawSelRect(p, rc, 'c' + i, rr, region, 'fv-sel-border', true);
      drawSelRect(p, rc, 'd' + i, rr, region, 'fv-sel-copy', true);
    });
  }
  rcEnd(rc);
}

/**
 * @param {{ x0: number, y0: number, x1: number, y1: number } | null} a
 * @param {{ x0: number, y0: number, x1: number, y1: number } | null} b
 */
function sameRect(a, b) {
  return !!a && !!b && a.x0 === b.x0 && a.y0 === b.y0 && a.x1 === b.x1 && a.y1 === b.y1;
}

/**
 * Content-coordinate rectangle of a range, clamped to the layout; null when nothing is visible.
 * @param {Layout} L @param {Range} rg
 */
function rangeRect(L, rg) {
  const r0 = clamp(rg.r0, 0, L.nRows - 1);
  const r1 = clamp(rg.r1, 0, L.nRows - 1);
  const c0 = clamp(rg.c0, 0, L.nCols - 1);
  const c1 = clamp(rg.c1, 0, L.nCols - 1);
  const rect = { x0: L.hdrW + L.colLeft[c0], y0: L.hdrH + L.rowTop[r0], x1: L.hdrW + L.colLeft[c1 + 1], y1: L.hdrH + L.rowTop[r1 + 1] };
  return rect.x1 > rect.x0 && rect.y1 > rect.y0 ? rect : null;
}

/**
 * r minus hole (up to four rectangles).
 * @param {{ x0: number, y0: number, x1: number, y1: number }} r
 * @param {{ x0: number, y0: number, x1: number, y1: number }} hole
 */
function subtractRect(r, hole) {
  if (hole.x1 <= r.x0 || hole.x0 >= r.x1 || hole.y1 <= r.y0 || hole.y0 >= r.y1) return [r];
  const out = [];
  if (hole.y0 > r.y0) out.push({ x0: r.x0, y0: r.y0, x1: r.x1, y1: hole.y0 });
  if (hole.y1 < r.y1) out.push({ x0: r.x0, y0: hole.y1, x1: r.x1, y1: r.y1 });
  const y0 = Math.max(r.y0, hole.y0);
  const y1 = Math.min(r.y1, hole.y1);
  if (hole.x0 > r.x0) out.push({ x0: r.x0, y0, x1: hole.x0, y1 });
  if (hole.x1 < r.x1) out.push({ x0: hole.x1, y0, x1: r.x1, y1 });
  return out;
}

/**
 * Draws a fill or a border box clipped to the pane's visible region (clipped sides lose their border).
 * Borders straddle the gridlines: the 2px range border runs from one pixel outside the range to its last
 * pixel (the range's own right/bottom gridline); the 1px active-cell outline sits exactly on the gridlines.
 * @param {Pane} p @param {Recycler} rc @param {string} key
 * @param {{ x0: number, y0: number, x1: number, y1: number }} rect
 * @param {{ x0: number, y0: number, x1: number, y1: number }} region
 * @param {string} cls @param {boolean} border
 */
function drawSelRect(p, rc, key, rect, region, cls, border) {
  const bw = border ? (cls === 'fv-sel-active' ? 1 : 2) : 0;
  let x0 = rect.x0 - bw;
  let y0 = rect.y0 - bw;
  let x1 = rect.x1 + (bw === 2 ? 1 : 0);
  let y1 = rect.y1 + (bw === 2 ? 1 : 0);
  const cl = x0 < region.x0;
  const ct = y0 < region.y0;
  const cr = x1 > region.x1;
  const cb = y1 > region.y1;
  x0 = Math.max(x0, region.x0);
  y0 = Math.max(y0, region.y0);
  x1 = Math.min(x1, region.x1);
  y1 = Math.min(y1, region.y1);
  if (x1 <= x0 || y1 <= y0) return;
  const el = rcGet(rc, key);
  let css = `left:${x0 - p.ox}px;top:${y0 - p.oy}px;width:${x1 - x0}px;height:${y1 - y0}px;`;
  if (bw && (cl || ct || cr || cb)) css += `border-width:${ct ? 0 : bw}px ${cr ? 0 : bw}px ${cb ? 0 : bw}px ${cl ? 0 : bw}px;`;
  setCss(el, css);
  setCls(el, cls);
}

/**
 * Images anchored to cells; each pane draws those intersecting its static area and visible region.
 * @param {Pane} p @param {SheetView} view @param {Layout} L
 * @param {{ x0: number, y0: number, x1: number, y1: number }} region
 */
function renderPaneImages(p, view, L, region) {
  const rc = p.imgs;
  rcBegin(rc);
  const right = p.name === 'main' || p.name === 'top';
  const bottom = p.name === 'main' || p.name === 'left';
  view.images.forEach((im, i) => {
    if (right ? im.x + im.w <= L.B : im.x >= L.B) return;
    if (bottom ? im.y + im.h <= L.A : im.y >= L.A) return;
    if (im.x + im.w < region.x0 || im.x > region.x1 || im.y + im.h < region.y0 || im.y > region.y1) return;
    const el = /** @type {RcEl & HTMLImageElement} */ (rcGet(rc, i));
    if (el._html !== im.src) {
      el._html = im.src;
      el.src = im.src;
      el.alt = '';
      el.draggable = false;
    }
    setCss(el, `left:${im.x - p.ox}px;top:${im.y - p.oy}px;width:${im.w}px;height:${im.h}px;`);
    setCls(el, 'fv-img');
  });
  rcEnd(rc);
}

// ----- RENDER: style table → CSS -----

/** Excel border line styles → [width px, CSS style]. 'hair' is a faint 1px line. */
/** @type {Record<string, [number, string]>} */
const BORDER_STYLES = {
  thin: [1, 'solid'],
  medium: [2, 'solid'],
  thick: [3, 'solid'],
  dotted: [1, 'dotted'],
  dashed: [1, 'dashed'],
  double: [3, 'double'],
  hair: [1, 'hair'],
  mediumDashed: [2, 'dashed'],
  dashDot: [1, 'dashed'],
  mediumDashDot: [2, 'dashed'],
  dashDotDot: [1, 'dotted'],
  mediumDashDotDot: [2, 'dashed'],
  slantDashDot: [2, 'dashed'],
};

/** Percentage of the pattern colour in Excel's gray patterns. */
/** @type {Record<string, number>} */
const GRAY_PATTERNS = { darkGray: 75, mediumGray: 50, lightGray: 25, gray125: 12.5, gray0625: 6.25 };

/** Metric-compatible fallbacks for common Office fonts. */
/** @type {Record<string, string[]>} */
const FONT_ALIASES = {
  calibri: ['Carlito'],
  'calibri light': ['Carlito'],
  cambria: ['Caladea'],
  arial: ['Liberation Sans', 'Arimo', 'Helvetica'],
  'times new roman': ['Liberation Serif', 'Tinos', 'Times'],
  'courier new': ['Liberation Mono', 'Cousine', 'Courier'],
  aptos: ['Segoe UI', 'Calibri', 'Carlito'],
  'aptos narrow': ['Arial Narrow', 'Calibri', 'Carlito'],
};

/** @type {Map<string, string>} */
const fontFamilyCache = new Map();

/** CSS font-family list for an Office font name (single-quoted, safe inside style attributes). @param {string} name */
function fontFamilyCss(name) {
  let css = fontFamilyCache.get(name);
  if (css) return css;
  const clean = name.replace(/['"\\;{}<>]/g, '').trim() || 'Calibri';
  const lower = clean.toLowerCase();
  const generic = /mono|courier|consolas|menlo|lucida console|fixedsys/.test(lower)
    ? 'monospace'
    : /times|cambria|georgia|garamond|palatino|book antiqua|bookman|century schoolbook|serif|mincho|song|ming/.test(lower) && !lower.includes('sans')
      ? 'serif'
      : 'sans-serif';
  css = [clean, ...(FONT_ALIASES[lower] || [])].map((f) => `'${f}'`).concat(generic).join(', ');
  fontFamilyCache.set(name, css);
  return css;
}

/** @param {number} pt @param {number} z */
function ptToPx(pt, z) {
  return Math.round(((pt * 4) / 3) * z * 100) / 100;
}

/** @param {string | undefined} color */
function normColor(color) {
  return typeof color === 'string' && color ? color.trim().toUpperCase() : undefined;
}

/**
 * Text colour: explicit colours are honoured; on an unfilled cell, black (the model's spelling of
 * "Automatic" for rich-text runs) and the workbook's default font colour count as automatic, which follows
 * the theme foreground so text stays readable in dark themes. Automatic text on a fill is black (Excel look).
 * @param {string | undefined} color @param {boolean} hasFill
 */
function cellFontColor(color, hasFill) {
  const g = /** @type {GridState} */ (G);
  const norm = normColor(color);
  if (norm && hasFill) return /** @type {string} */ (color);
  if (norm && norm !== '#000000' && norm !== g.defaultFontColor) return g.dark ? readableOnDark(/** @type {string} */ (color)) : /** @type {string} */ (color);
  return hasFill ? '#000000' : '';
}

/** Explicit colours already adjusted for the current dark editor background. @type {Map<string, string>} */
const darkColorCache = new Map();
/** Relative luminance of the editor background the cache was built for (-1 = not measured yet). */
let darkBgLuminance = -1;

/**
 * Dark themes paint unfilled cells with the editor background, so dark explicit colours (e.g. '#404040' labels,
 * navy borders, pure blue) would vanish. Colours with less than 3:1 contrast against the background get their
 * lightness mirrored (hue kept, like Office's dark-cell mode) and raised until they reach 4.5:1. Filled cells keep
 * the workbook's colours exactly.
 * @param {string} color
 */
function readableOnDark(color) {
  const norm = normColor(color);
  if (!norm || !/^#[0-9A-F]{6}$/.test(norm)) return color;
  let out = darkColorCache.get(norm);
  if (out) return out;
  if (darkBgLuminance < 0) darkBgLuminance = cssColorLuminance(getComputedStyle(document.documentElement).getPropertyValue('--vscode-editor-background')) ?? 0.012;
  const rgb = [1, 3, 5].map((i) => parseInt(norm.slice(i, i + 2), 16) / 255);
  const contrast = (/** @type {number} */ lum) => (Math.max(lum, darkBgLuminance) + 0.05) / (Math.min(lum, darkBgLuminance) + 0.05);
  if (contrast(relLuminance(rgb)) >= 3) out = color;
  else {
    const [hue, sat, light] = rgbToHsl(rgb);
    let l = Math.max(light, 1 - light);
    let next = hslToRgb(hue, sat, l);
    while (contrast(relLuminance(next)) < 4.5 && l < 0.97) {
      l = Math.min(0.97, l + 0.03);
      next = hslToRgb(hue, sat, l);
    }
    out = '#' + next.map((v) => Math.round(v * 255).toString(16).padStart(2, '0')).join('').toUpperCase();
  }
  darkColorCache.set(norm, out);
  return out;
}

/** @param {number[]} rgb channels 0..1 */
function relLuminance(rgb) {
  const [r, g, b] = rgb.map((v) => (v <= 0.03928 ? v / 12.92 : ((v + 0.055) / 1.055) ** 2.4));
  return 0.2126 * r + 0.7152 * g + 0.0722 * b;
}

/** Luminance of a '#rgb' / '#rrggbb[aa]' / 'rgb(...)' CSS colour, or undefined. @param {string} css */
function cssColorLuminance(css) {
  const s = css.trim();
  let m = /^#([0-9a-f]{3,8})$/i.exec(s);
  if (m) {
    let hex = m[1];
    if (hex.length <= 4) hex = [...hex].map((ch) => ch + ch).join('');
    return relLuminance([0, 2, 4].map((i) => parseInt(hex.slice(i, i + 2), 16) / 255));
  }
  m = /^rgba?\(\s*([\d.]+)[\s,]+([\d.]+)[\s,]+([\d.]+)/i.exec(s);
  return m ? relLuminance([m[1], m[2], m[3]].map((v) => Number(v) / 255)) : undefined;
}

/** @param {number[]} rgb @returns {[number, number, number]} */
function rgbToHsl(rgb) {
  const [r, g, b] = rgb;
  const max = Math.max(r, g, b);
  const min = Math.min(r, g, b);
  const l = (max + min) / 2;
  if (max === min) return [0, 0, l];
  const d = max - min;
  const s = l > 0.5 ? d / (2 - max - min) : d / (max + min);
  const hue = max === r ? (g - b) / d + (g < b ? 6 : 0) : max === g ? (b - r) / d + 2 : (r - g) / d + 4;
  return [hue / 6, s, l];
}

/** @param {number} hue @param {number} s @param {number} l @returns {number[]} */
function hslToRgb(hue, s, l) {
  if (!s) return [l, l, l];
  const q = l < 0.5 ? l * (1 + s) : l + s - l * s;
  const p = 2 * l - q;
  const channel = (/** @type {number} */ t) => {
    if (t < 0) t += 1;
    if (t > 1) t -= 1;
    if (t < 1 / 6) return p + (q - p) * 6 * t;
    if (t < 1 / 2) return q;
    if (t < 2 / 3) return p + (q - p) * (2 / 3 - t) * 6;
    return p;
  };
  return [channel(hue + 1 / 3), channel(hue), channel(hue - 1 / 3)];
}

/**
 * Underline / strikethrough. One text-decoration has one line style, so with a double underline the (always
 * single) strikethrough is drawn by an inner span instead (strikeInside, `.fv-strike`).
 * @param {FontStyle} f
 */
function textDecorationCss(f) {
  const lines = [];
  const double = f.underline === 'double' || f.underline === 'doubleAccounting';
  if (f.underline) lines.push('underline');
  if (f.strike && !double) lines.push('line-through');
  if (!lines.length) return '';
  return `text-decoration:${lines.join(' ')}${double ? ' double' : ''};`;
}

/** Strikethrough that must be drawn on an inner span (see textDecorationCss). @param {FontStyle} f */
function strikeInside(f) {
  return !!f.strike && (f.underline === 'double' || f.underline === 'doubleAccounting');
}

/**
 * @param {BorderEdge | undefined} e @param {boolean} hasFill
 * @returns {Edge | null}
 */
function edgeInfo(e, hasFill) {
  if (!e || !e.style) return null;
  const spec = BORDER_STYLES[e.style];
  if (!spec) return null;
  const g = /** @type {GridState} */ (G);
  const color = e.color ? (!hasFill && g.dark ? readableOnDark(e.color) : e.color) : hasFill ? '#000000' : 'var(--fv-auto-border)';
  const [w, kind] = spec;
  const rank = BORDER_RANK.indexOf(e.style);
  if (kind === 'hair') return { w, css: `1px solid color-mix(in srgb, ${color} 55%, transparent)`, rank };
  return { w, css: `${w}px ${kind} ${color}`, rank };
}

/**
 * SVG background for diagonal borders.
 * @param {BorderEdge & { up?: boolean, down?: boolean }} d @param {boolean} hasFill
 */
function diagonalImage(d, hasFill) {
  const g = /** @type {GridState} */ (G);
  const spec = BORDER_STYLES[d.style] || BORDER_STYLES.thin;
  const explicit = d.color && !hasFill && g.dark ? readableOnDark(d.color) : d.color;
  const color = (explicit || (hasFill || !g.dark ? '#000000' : '#C8C8C8')).replace(/[^#\w]/g, '');
  const dash = spec[1] === 'dashed' ? " stroke-dasharray='4 2'" : spec[1] === 'dotted' ? " stroke-dasharray='1 2'" : '';
  const stroke = `stroke='${color}' stroke-width='${spec[0]}'${dash} vector-effect='non-scaling-stroke'`;
  let lines = '';
  if (d.down) lines += `<line x1='0' y1='0' x2='100' y2='100' ${stroke}/>`;
  if (d.up) lines += `<line x1='0' y1='100' x2='100' y2='0' ${stroke}/>`;
  const svg = `<svg xmlns='http://www.w3.org/2000/svg' viewBox='0 0 100 100' preserveAspectRatio='none'>${lines}</svg>`;
  return `url("data:image/svg+xml,${encodeURIComponent(svg)}")`;
}

/** @param {{ type: string, fg?: string, bg?: string }} p */
function patternCss(p) {
  const fg = p.fg || '#000000';
  const bg = p.bg || '#FFFFFF';
  const gray = GRAY_PATTERNS[p.type];
  if (gray !== undefined) return { color: `color-mix(in srgb, ${fg} ${gray}%, ${bg})`, image: '' };
  const t = p.type.startsWith('dark') ? 2 : 1;
  const line = (/** @type {number} */ deg) => `repeating-linear-gradient(${deg}deg, ${fg} 0 ${t}px, transparent ${t}px 4px)`;
  /** @type {string[]} */
  let images = [];
  switch (p.type.replace(/^(dark|light)/, '')) {
    case 'Horizontal':
      images = [line(0)];
      break;
    case 'Vertical':
      images = [line(90)];
      break;
    case 'Down':
      images = [line(45)];
      break;
    case 'Up':
      images = [line(-45)];
      break;
    case 'Grid':
      images = [line(0), line(90)];
      break;
    case 'Trellis':
      images = [line(45), line(-45)];
      break;
    default:
      return { color: `color-mix(in srgb, ${fg} 50%, ${bg})`, image: '' };
  }
  return { color: bg, image: images.join(',') };
}

/** @param {{ angle: number, stops: { position: number, color: string }[] }} gr */
function gradientCss(gr) {
  const stops = gr.stops.map((s) => `${s.color} ${Math.round(clamp(s.position, 0, 1) * 1000) / 10}%`).join(', ');
  return `linear-gradient(${90 + (gr.angle || 0)}deg, ${stops})`;
}

/**
 * Cached, zoom-dependent rendering info of a style index.
 * @param {number} s
 * @returns {StyleInfo}
 */
function styleInfo(s) {
  const g = /** @type {GridState} */ (G);
  let info = g.styleCache.get(s);
  if (!info) {
    info = styleInfoRaw(g.styles[s], g.styleZoom / 100);
    g.styleCache.set(s, info);
  }
  return info;
}

/**
 * @param {CellStyle | undefined} st @param {number} z
 * @returns {StyleInfo}
 */
function styleInfoRaw(st, z) {
  const g = /** @type {GridState} */ (G);
  st = st || {};
  const def = g.meta.defaultFont || { name: 'Calibri', size: 11 };
  // Fill
  /** @type {string[]} */
  const images = [];
  let bgColor = '';
  const pat = st.pattern;
  if (st.gradient && st.gradient.stops && st.gradient.stops.length) images.push(gradientCss(st.gradient));
  else if (pat && pat.type && pat.type !== 'none' && pat.type !== 'solid') {
    const pc = patternCss(pat);
    bgColor = pc.color;
    if (pc.image) images.push(pc.image);
  } else if (st.fill) bgColor = st.fill;
  else if (pat && pat.type === 'solid' && pat.fg) bgColor = pat.fg;
  const hasFill = !!bgColor || images.length > 0;
  // Font
  const f = st.font || {};
  const family = f.name || def.name || 'Calibri';
  const fontPx = ptToPx(f.size || def.size || 11, z);
  let css = '';
  if (f.name && f.name !== def.name) css += `font-family:${fontFamilyCss(f.name)};`;
  if (f.size && f.size !== def.size) css += `font-size:${fontPx}px;`;
  if (f.bold) css += 'font-weight:700;';
  if (f.italic) css += 'font-style:italic;';
  css += textDecorationCss(f);
  const color = cellFontColor(f.color, hasFill);
  if (color) css += `color:${color};`;
  // Borders
  const b = st.border || {};
  const top = edgeInfo(b.top, hasFill);
  const right = edgeInfo(b.right, hasFill);
  const bottom = edgeInfo(b.bottom, hasFill);
  const left = edgeInfo(b.left, hasFill);
  const dg = b.diagonal;
  const diag = dg && dg.style && (dg.up || dg.down) ? diagonalImage(dg, hasFill) : '';
  if (diag) images.unshift(diag);
  if (bgColor) css += `background-color:${bgColor};`;
  if (images.length) css += `background-image:${images.join(',')};background-size:100% 100%;background-repeat:no-repeat;`;
  if (diag && images.length > 1) css = css.replace('background-size:100% 100%;background-repeat:no-repeat;', `background-size:100% 100%${',auto'.repeat(images.length - 1)};background-repeat:no-repeat${',repeat'.repeat(images.length - 1)};`);
  else if (!diag && images.length) css = css.replace('background-size:100% 100%;background-repeat:no-repeat;', '');
  // Alignment
  const a = st.align || {};
  /** @type {StyleInfo['h']} */
  let hAlign;
  switch (a.h) {
    case 'left':
    case 'center':
    case 'right':
    case 'justify':
    case 'distributed':
    case 'fill':
    case 'centerContinuous':
      hAlign = a.h;
      break;
    default:
      hAlign = undefined;
  }
  const wrap = !!a.wrap || hAlign === 'justify' || hAlign === 'distributed' || a.v === 'justify' || a.v === 'distributed';
  const vcls = a.v === 'top' ? ' fv-vt' : a.v === 'middle' || a.v === 'distributed' || a.v === 'justify' ? ' fv-vm' : '';
  let rot = a.rotation ?? 0;
  if (typeof rot === 'number') {
    if (rot === 255) rot = 'vertical';
    else if (rot > 90 && rot <= 180) rot = 90 - rot;
    else rot = clamp(Math.round(rot), -90, 90);
  } else if (rot !== 'vertical') rot = 0;
  return {
    css,
    vcls,
    hasFill,
    bg: bgColor,
    visual: hasFill || !!(top || right || bottom || left || diag),
    h: hAlign,
    wrap,
    shrink: !!a.shrink && !wrap,
    indent: Math.max(0, a.indent || 0) * 9 * z,
    rot,
    top,
    right,
    bottom,
    left,
    font: `${f.italic ? 'italic ' : ''}${f.bold ? 'bold ' : ''}${fontPx}px ${fontFamilyCss(family)}`,
    fontPx,
    family: fontFamilyCss(family),
    bold: !!f.bold,
    italic: !!f.italic,
    autoColor: !normColor(f.color) || normColor(f.color) === '#000000' || normColor(f.color) === g.defaultFontColor,
    fontColor: f.color,
    strikeIn: strikeInside(f),
    va: f.vertAlign,
  };
}

// ----- RENDER: number-format colours -----
// `[Red]0.00;[Blue]-0.00` etc.: Excel colours the displayed value by the format section it uses, and the
// format colour wins over the font colour. The host formats the text; the colour is derived here from the
// style's format code.

/** @typedef {{ op: string, value: number } | null} FmtCond */
/** @typedef {{ color: string | undefined, cond: FmtCond, text: boolean }} FmtSection */

/** Excel's eight named format colours. @type {Record<string, string>} */
const FMT_COLORS = { black: '#000000', blue: '#0000FF', cyan: '#00FFFF', green: '#00FF00', magenta: '#FF00FF', red: '#FF0000', white: '#FFFFFF', yellow: '#FFFF00' };

/** [Color1]..[Color56] = legacy indexed palette entries 8..63. */
const FMT_PALETTE = (
  '000000 FFFFFF FF0000 00FF00 0000FF FFFF00 FF00FF 00FFFF 800000 008000 000080 808000 800080 008080 C0C0C0 808080 ' +
  '9999FF 993366 FFFFCC CCFFFF 660066 FF8080 0066CC CCCCFF 000080 FF00FF FFFF00 00FFFF 800080 800000 008080 0000FF ' +
  '00CCFF CCFFFF CCFFCC FFFF99 99CCFF FF99CC CC99FF FFCC99 3366FF 33CCCC 99CC00 FFCC00 FF9900 FF6600 666699 969696 ' +
  '003366 339966 003300 333300 993300 993366 333399 333333'
)
  .split(' ')
  .map((hex) => '#' + hex);

/** @type {Map<string, FmtSection[] | null>} */
const fmtCache = new Map();

/**
 * Sections of a format code that carry a colour (null when none does).
 * @param {string} fmt
 * @returns {FmtSection[] | null}
 */
function parseFmtColors(fmt) {
  let parsed = fmtCache.get(fmt);
  if (parsed !== undefined) return parsed;
  /** @type {FmtSection[]} */
  const sections = [];
  /** @type {string | undefined} */
  let color;
  /** @type {FmtCond} */
  let cond = null;
  let text = false;
  const flush = () => {
    sections.push({ color, cond, text });
    color = undefined;
    cond = null;
    text = false;
  };
  for (let i = 0; i < fmt.length; i++) {
    const ch = fmt[i];
    if (ch === '"') {
      const end = fmt.indexOf('"', i + 1);
      i = end < 0 ? fmt.length : end;
    } else if (ch === '\\') i++;
    else if (ch === '@') text = true;
    else if (ch === ';') flush();
    else if (ch === '[') {
      const end = fmt.indexOf(']', i + 1);
      const token = fmt.slice(i + 1, end < 0 ? fmt.length : end).trim();
      i = end < 0 ? fmt.length : end;
      const lower = token.toLowerCase();
      const indexed = /^color\s*(\d{1,2})$/.exec(lower);
      const c = /^(<=|>=|<>|<|>|=)\s*(-?\d+(?:\.\d+)?)$/.exec(token);
      if (FMT_COLORS[lower]) color = FMT_COLORS[lower];
      else if (indexed && Number(indexed[1]) >= 1 && Number(indexed[1]) <= 56) color = FMT_PALETTE[Number(indexed[1]) - 1];
      else if (c) cond = { op: c[1], value: Number(c[2]) };
    }
  }
  flush();
  parsed = sections.some((s) => s.color) ? sections : null;
  if (fmtCache.size > 2000) fmtCache.clear();
  fmtCache.set(fmt, parsed);
  return parsed;
}

/** @param {FmtCond} cond @param {number} v */
function fmtCondMatches(cond, v) {
  if (!cond) return false;
  switch (cond.op) {
    case '<':
      return v < cond.value;
    case '<=':
      return v <= cond.value;
    case '>':
      return v > cond.value;
    case '>=':
      return v >= cond.value;
    case '=':
      return v === cond.value;
    default:
      return v !== cond.value;
  }
}

/**
 * Colour of a value under a format code, or undefined.
 * @param {string | undefined} fmt @param {CellData} cell
 */
function numFmtColor(fmt, cell) {
  if (!fmt || !fmt.includes('[')) return undefined;
  const sections = parseFmtColors(fmt);
  if (!sections) return undefined;
  const v = cell.v;
  if (typeof v !== 'number') {
    if (cell.t !== 's') return undefined;
    // Text: the 4th section, or a lone section containing @.
    const textSection = sections[3] ?? (sections.length === 1 && sections[0].text ? sections[0] : undefined);
    return textSection?.color;
  }
  /** @type {FmtSection | undefined} */
  let section;
  if (sections[0].cond || sections[1]?.cond) {
    if (fmtCondMatches(sections[0].cond, v)) section = sections[0];
    else if (sections[1] && (sections[1].cond ? fmtCondMatches(sections[1].cond, v) : true)) section = sections[1];
    else section = sections[2] ?? sections[1];
  } else {
    const numeric = sections.filter((s, i) => i < 3);
    if (numeric.length === 1) section = numeric[0];
    else if (numeric.length === 2) section = v < 0 ? numeric[1] : numeric[0];
    else section = v > 0 ? numeric[0] : v < 0 ? numeric[1] : numeric[2];
  }
  return section?.color;
}

/** @type {CanvasRenderingContext2D | null} */
let measureCtx = null;
/** The font last assigned to measureCtx. */
let measureFont = '';
/** @type {Map<string, number>} */
const measureCache = new Map();

/** Text width in px for a canvas font (cached; never touches the DOM layout). @param {string} font @param {string} text */
function measureText(font, text) {
  const key = font + '\u0000' + text;
  let w = measureCache.get(key);
  if (w !== undefined) return w;
  if (!measureCtx) measureCtx = document.createElement('canvas').getContext('2d');
  if (!measureCtx) return text.length * 7;
  if (measureCache.size > 20000) measureCache.clear();
  // Assigning ctx.font parses the font string: only when it changes.
  if (measureFont !== font) {
    measureCtx.font = font;
    measureFont = font;
  }
  w = measureCtx.measureText(text).width;
  measureCache.set(key, w);
  return w;
}

// ----- RENDER: cell values -----

/** @param {CellData | null | undefined} cell */
function isEmptyCell(cell) {
  if (!cell || cell.t === 'z') return true;
  return (cell.v === null || cell.v === undefined || cell.v === '') && !cell.w;
}

/** Text the grid shows for a cell (number format already applied by the host). @param {CellData | null | undefined} cell */
function displayText(cell) {
  if (!cell || cell.t === 'z') return '';
  if (cell.w !== undefined && cell.w !== null) return cell.w;
  const v = cell.v;
  if (v === null || v === undefined) return '';
  switch (cell.t) {
    case 'n':
      return typeof v === 'number' ? formatGeneral(v) : String(v);
    case 'b':
      return v ? 'TRUE' : 'FALSE';
    case 'd':
      return typeof v === 'number' ? serialToDateString(v) : String(v);
    default:
      return String(v);
  }
}

/** Text whose first letter (strong directional character) is from a right-to-left script. */
const RTL_TEXT_RE = /^\P{L}*(?=\p{L})[\p{Script=Hebrew}\p{Script=Arabic}\p{Script=Syriac}\p{Script=Thaana}\p{Script=Nko}\p{Script=Samaritan}\p{Script=Mandaic}\p{Script=Adlam}]/u;

/** Excel "General" alignment. @param {CellData | null | undefined} cell */
function generalAlign(cell) {
  if (!cell) return 'left';
  if (cell.t === 'n' || cell.t === 'd') return 'right';
  if (cell.t === 'b' || cell.t === 'e') return 'center';
  // Excel's "Context" reading order: text whose first letter is from a right-to-left script aligns right.
  return RTL_TEXT_RE.test(displayText(cell)) ? 'right' : 'left';
}

/** Excel "General" number format (up to ~11 significant characters). @param {number} n */
function formatGeneral(n) {
  if (!Number.isFinite(n)) return '#NUM!';
  if (Number.isInteger(n) && Math.abs(n) < 1e11) return String(n);
  const a = Math.abs(n);
  if (a >= 1e11 || a < 1e-9) {
    return n
      .toExponential(5)
      .replace(/\.?0+e/, 'e')
      .replace(/e([+-])(\d)$/, 'e$10$2')
      .toUpperCase();
  }
  let s = n.toPrecision(10);
  if (s.includes('.')) s = s.replace(/0+$/, '').replace(/\.$/, '');
  return s;
}

/**
 * Excel serial → locale date/time text (formula bar / fallback display).
 * @param {number} serial
 */
function serialToDateString(serial) {
  const g = /** @type {GridState} */ (G);
  let days = serial + (g.meta.date1904 ? 1462 : 0);
  if (!g.meta.date1904 && days < 61) days += 1; // Excel's fictitious 1900-02-29
  const ms = Math.round((days - 25569) * 86400000);
  const date = new Date(ms);
  if (Number.isNaN(date.getTime())) return String(serial);
  const hasTime = Math.abs(serial - Math.floor(serial)) > 1e-9;
  const opts = { timeZone: 'UTC' };
  if (serial < 1 && serial >= 0) return date.toLocaleTimeString(undefined, opts);
  return hasTime ? `${date.toLocaleDateString(undefined, opts)} ${date.toLocaleTimeString(undefined, opts)}` : date.toLocaleDateString(undefined, opts);
}

/**
 * Excel serial → editable date/time text that the host reads back the same in every locale (parseCellInput knows ISO
 * and m/d/yyyy only): `yyyy-mm-dd`, `yyyy-mm-dd hh:mm:ss`, or `hh:mm:ss` for a time alone (+ `.mmm` when there are
 * milliseconds). A locale text such as 05/01/2024 (en-GB) would be read back as May 1.
 * @param {number} serial
 */
function serialToEditText(serial) {
  const g = /** @type {GridState} */ (G);
  let days = serial + (g.meta.date1904 ? 1462 : 0);
  if (!g.meta.date1904 && days < 61) days += 1; // Excel's fictitious 1900-02-29
  const date = new Date(Math.round((days - 25569) * 86400000));
  if (Number.isNaN(date.getTime())) return String(serial);
  const two = (/** @type {number} */ n) => String(n).padStart(2, '0');
  const ms = date.getUTCMilliseconds();
  const time = `${two(date.getUTCHours())}:${two(date.getUTCMinutes())}:${two(date.getUTCSeconds())}${ms ? '.' + String(ms).padStart(3, '0') : ''}`;
  if (serial < 1 && serial >= 0) return time;
  const day = `${String(date.getUTCFullYear()).padStart(4, '0')}-${two(date.getUTCMonth() + 1)}-${two(date.getUTCDate())}`;
  const hasTime = date.getUTCHours() || date.getUTCMinutes() || date.getUTCSeconds() || ms;
  return hasTime ? `${day} ${time}` : day;
}

/** Value shown in the formula bar: `=formula` (`{=formula}`), or the raw value. @param {CellData | null | undefined} cell */
function rawValue(cell) {
  if (!cell || cell.t === 'z') return '';
  // Legacy (Ctrl+Shift+Enter) array formulas in braces, like Excel's formula bar; dynamic arrays have none.
  if (cell.f) return cell.array ? `{=${cell.f}}` : '=' + cell.f;
  // A delimited file's number shows its field text (007, 1e5, 50%), the same as the cell and the copy.
  if (G?.kind === 'csv' && cell.t === 'n' && typeof cell.w === 'string') return cell.w;
  const v = cell.v;
  if (v === null || v === undefined) return cell.w ?? '';
  switch (cell.t) {
    case 'n':
      return typeof v === 'number' ? formulaBarNumber(v) : String(v);
    case 'd':
      return typeof v === 'number' ? serialToEditText(v) : String(v);
    case 'b':
      return v ? 'TRUE' : 'FALSE';
    default:
      return String(v);
  }
}

/**
 * A number as Excel's formula bar shows it (measured with UI Automation): 15 significant digits, written out in full
 * while that takes at most 21 characters (100000000000000000000, 0.000000000001), else scientific (1E+21, 1E-20,
 * 1.23456789012345E-12).
 * @param {number} n
 */
function formulaBarNumber(n) {
  if (!Number.isFinite(n)) return String(n);
  if (n === 0) return '0';
  const [mantissa, e] = Number(n.toPrecision(15)).toExponential().split('e');
  const exp = Number(e);
  const digits = mantissa.replace(/^-/, '').replace('.', '');
  const sign = n < 0 ? '-' : '';
  let full;
  if (exp < 0) full = `0.${'0'.repeat(-exp - 1)}${digits}`;
  else if (digits.length <= exp + 1) full = digits + '0'.repeat(exp + 1 - digits.length);
  else full = `${digits.slice(0, exp + 1)}.${digits.slice(exp + 1)}`;
  if (full.length <= 21) return sign + full;
  return `${mantissa}E${exp < 0 ? '-' : '+'}${String(Math.abs(exp)).padStart(2, '0')}`;
}

/** @param {SheetMeta} sm @param {number} r */
function rowStyleIndex(sm, r) {
  const info = sm.rows[r];
  return info && info.s ? info.s : 0;
}

/** Binary search of a cell in a row's ascending cell list. @param {CellData[]} cells @param {number} c */
function findCell(cells, c) {
  let lo = 0;
  let hi = cells.length - 1;
  while (lo <= hi) {
    const mid = (lo + hi) >> 1;
    const cc = cells[mid].c;
    if (cc === c) return cells[mid];
    if (cc < c) lo = mid + 1;
    else hi = mid - 1;
  }
  return null;
}

/** First index with cells[i].c >= c. @param {CellData[]} cells @param {number} c */
function lowerBound(cells, c) {
  let lo = 0;
  let hi = cells.length;
  while (lo < hi) {
    const mid = (lo + hi) >> 1;
    if (cells[mid].c < c) lo = mid + 1;
    else hi = mid;
  }
  return lo;
}

/** 0 → A, 25 → Z, 26 → AA. @param {number} c */
function colName(c) {
  let s = '';
  let n = c + 1;
  while (n > 0) {
    const m = (n - 1) % 26;
    s = String.fromCharCode(65 + m) + s;
    n = (n - m - 1) / 26;
  }
  return s;
}

/** 'A' → 0, 'AA' → 26; -1 when invalid. @param {string} letters */
function colIndex(letters) {
  let n = 0;
  for (const ch of letters.toUpperCase()) {
    const code = ch.charCodeAt(0) - 64;
    if (code < 1 || code > 26) return -1;
    n = n * 26 + code;
  }
  return n - 1;
}

// ----- SELECTION -----

/** @param {SheetView} view @param {Range} rg */
function isFullRows(view, rg) {
  return rg.c0 === 0 && rg.c1 >= view.maxC - 1;
}

/** @param {SheetView} view @param {Range} rg */
function isFullCols(view, rg) {
  return rg.r0 === 0 && rg.r1 >= view.maxR - 1;
}

/** @param {Cell} a @param {Cell} b @returns {Range} */
function rangeOf(a, b) {
  return { r0: Math.min(a.r, b.r), c0: Math.min(a.c, b.c), r1: Math.max(a.r, b.r), c1: Math.max(a.c, b.c) };
}

/**
 * Grows a range until it contains every merge it touches.
 * @param {SheetView} view @param {Range} rg
 */
function snapRange(view, rg) {
  const merges = view.meta.merges;
  if (!merges.length) return rg;
  let { r0, c0, r1, c1 } = rg;
  for (let guard = 0, changed = true; changed && guard < 64; guard++) {
    changed = false;
    for (const mi of mergesInRows(view, r0, r1)) {
      const m = merges[mi];
      if (m.r1 < r0 || m.r0 > r1 || m.c1 < c0 || m.c0 > c1) continue;
      if (m.r0 < r0) (r0 = m.r0), (changed = true);
      if (m.c0 < c0) (c0 = m.c0), (changed = true);
      if (m.r1 > r1) (r1 = m.r1), (changed = true);
      if (m.c1 > c1) (c1 = m.c1), (changed = true);
    }
  }
  return { r0, c0, r1, c1 };
}

/** @param {SheetView} view */
function initialSelection(view) {
  const L = view.L;
  const r = L ? visibleRow(L, 0) : 0;
  const c = L ? visibleCol(L, 0) : 0;
  const m = masterOf(view, r, c);
  return { ranges: [cellArea(view, m.r, m.c)], active: m, anchor: m, cursor: m };
}

/**
 * Validates a persisted selection.
 * @param {SheetView} view @param {any} saved
 * @returns {Selection | null}
 */
function restoreSelection(view, saved) {
  if (!saved || !Array.isArray(saved.ranges) || !saved.ranges.length || !saved.active) return null;
  const okInt = (/** @type {any} */ n, /** @type {number} */ max) => Number.isInteger(n) && n >= 0 && n < max;
  /** @type {Range[]} */
  const ranges = [];
  for (const rg of saved.ranges.slice(0, 256)) {
    if (!rg || !okInt(rg.r0, view.maxR) || !okInt(rg.r1, view.maxR) || !okInt(rg.c0, view.maxC) || !okInt(rg.c1, view.maxC)) return null;
    if (rg.r0 > rg.r1 || rg.c0 > rg.c1) return null;
    ranges.push({ r0: rg.r0, c0: rg.c0, r1: rg.r1, c1: rg.c1 });
  }
  const cellOk = (/** @type {any} */ p) => p && okInt(p.r, view.maxR) && okInt(p.c, view.maxC);
  if (!cellOk(saved.active)) return null;
  const active = { r: saved.active.r, c: saved.active.c };
  const anchor = cellOk(saved.anchor) ? { r: saved.anchor.r, c: saved.anchor.c } : active;
  const cursor = cellOk(saved.cursor) ? { r: saved.cursor.r, c: saved.cursor.c } : anchor;
  return { ranges, active, anchor, cursor };
}

/**
 * Replaces the selection.
 * @param {SheetView} view @param {Range[]} ranges @param {Cell} active
 * @param {{ anchor?: Cell, cursor?: Cell, reveal?: Cell | null }} [opts]
 */
function setSelection(view, ranges, active, opts = {}) {
  view.sel = { ranges, active, anchor: opts.anchor ?? active, cursor: opts.cursor ?? opts.anchor ?? active };
  growLayout(view, Math.max(active.r, view.sel.cursor.r), Math.max(active.c, view.sel.cursor.c));
  selectionChanged(view, opts.reveal === undefined ? active : opts.reveal);
}

/**
 * The range from the anchor to `cursor` (grown over merges). While the last range is whole rows (columns), as after
 * Shift+Space or a header click, keyboard extension keeps whole rows (columns) like Excel.
 * @param {SheetView} view @param {Cell} cursor
 */
function extendedRange(view, cursor) {
  const sel = view.sel;
  const last = sel.ranges[sel.ranges.length - 1];
  const rg = rangeOf(sel.anchor, cursor);
  if (last && isFullRows(view, last)) (rg.c0 = 0), (rg.c1 = view.maxC - 1);
  if (last && isFullCols(view, last)) (rg.r0 = 0), (rg.r1 = view.maxR - 1);
  return snapRange(view, rg);
}

/**
 * @param {SheetView} view @param {Cell | null} reveal
 */
function selectionChanged(view, reveal) {
  if (!G) return;
  G.selVersion++;
  computeHeaderSel(view);
  if (reveal) scrollCellIntoView(view, reveal.r, reveal.c);
  scheduleRender();
  updateFormulaBar();
  scheduleStats();
  saveGridState();
  announceActive();
}

/** Single cell (snapped to its merge). @param {SheetView} view @param {number} r @param {number} c @param {boolean} add */
function selectCell(view, r, c, add = false) {
  const m = masterOf(view, r, c);
  const area = cellArea(view, m.r, m.c);
  const ranges = add ? [...view.sel.ranges, area] : [area];
  setSelection(view, ranges, m);
}

/**
 * Ctrl+click (Ctrl+drag) on selected cells deselects them, like Excel 365: every range of `base` is split around the
 * hole (measured in Excel: the part below it, then right of it, left of it and above it, in place of the range), and
 * the active cell becomes the top-left cell of the last piece of the last range that was split. When nothing would
 * stay selected, the selection is `base` (Excel keeps a single cell that is Ctrl+clicked).
 * @param {SheetView} view @param {Selection} base  the selection before the click @param {Range} hole
 */
function deselectCells(view, base, hole) {
  /** @type {Range[]} */
  const ranges = [];
  /** @type {Range | undefined} */
  let lastPiece;
  let split = false;
  for (const rg of base.ranges) {
    if (hole.r1 < rg.r0 || hole.r0 > rg.r1 || hole.c1 < rg.c0 || hole.c0 > rg.c1) {
      ranges.push(rg);
      continue;
    }
    split = true;
    const r0 = Math.max(rg.r0, hole.r0);
    const r1 = Math.min(rg.r1, hole.r1);
    /** @type {Range[]} */
    const pieces = [];
    if (hole.r1 < rg.r1) pieces.push({ r0: hole.r1 + 1, c0: rg.c0, r1: rg.r1, c1: rg.c1 });
    if (hole.c1 < rg.c1) pieces.push({ r0, c0: hole.c1 + 1, r1, c1: rg.c1 });
    if (hole.c0 > rg.c0) pieces.push({ r0, c0: rg.c0, r1, c1: hole.c0 - 1 });
    if (hole.r0 > rg.r0) pieces.push({ r0: rg.r0, c0: rg.c0, r1: hole.r0 - 1, c1: rg.c1 });
    if (pieces.length) lastPiece = pieces[pieces.length - 1];
    ranges.push(...pieces);
  }
  if (!split || !ranges.length) {
    if (view.sel !== base) {
      view.sel = base;
      selectionChanged(view, null);
    }
    return;
  }
  // A range removed whole leaves no piece: the active cell stays when still selected, else the last range's first cell.
  const last = ranges[ranges.length - 1];
  const p = lastPiece ? { r: lastPiece.r0, c: lastPiece.c0 } : selectionContainsIn(ranges, base.active) ? base.active : { r: last.r0, c: last.c0 };
  setSelection(view, ranges, masterOf(view, p.r, p.c), { reveal: null });
}

/** Extends the last range from the anchor to (r, c). @param {SheetView} view @param {number} r @param {number} c */
function extendSelection(view, r, c, reveal = true) {
  const sel = view.sel;
  const rg = snapRange(view, rangeOf(sel.anchor, { r, c }));
  const ranges = sel.ranges.slice(0, -1).concat([rg]);
  setSelection(view, ranges, sel.active, { anchor: sel.anchor, cursor: { r, c }, reveal: reveal ? { r, c } : null });
}

/**
 * Whole rows a..b (or columns), from a header click / drag. The active cell is the first cell of row (column)
 * `activeIdx` shown in the window, like Excel, so selecting a header never scrolls and the next arrow key starts
 * where the user is looking. Merged cells do not widen the range: Excel's header click on column D selects D:D even
 * where B35:D35 is merged (the name box and Ctrl/Shift+Space do grow over merges, see snapRange).
 * @param {SheetView} view @param {'rows' | 'cols'} mode @param {number} a @param {number} b
 * @param {boolean | 'last'} add  true = new range, false = replace all, 'last' = replace the last range (Shift+click)
 * @param {number} [activeIdx]
 */
function selectLines(view, mode, a, b, add, activeIdx = a) {
  const lo = Math.min(a, b);
  const hi = Math.max(a, b);
  /** @type {Range} */
  const rg = mode === 'rows' ? { r0: lo, r1: hi, c0: 0, c1: view.maxC - 1 } : { r0: 0, r1: view.maxR - 1, c0: lo, c1: hi };
  const shown = firstShownCell(view);
  const active = mode === 'rows' ? masterOf(view, activeIdx, shown.c) : masterOf(view, shown.r, activeIdx);
  const keep = add === 'last' ? view.sel.ranges.slice(0, -1) : add ? view.sel.ranges : [];
  const anchor = mode === 'rows' ? { r: activeIdx, c: active.c } : { r: active.r, c: activeIdx };
  // Shift+click keeps the active cell of the range being extended.
  const keepActive = add === 'last' && selectionContainsIn([rg], view.sel.active);
  setSelection(view, [...keep, rg], keepActive ? view.sel.active : active, { anchor, cursor: mode === 'rows' ? { r: b, c: active.c } : { r: active.r, c: b }, reveal: null });
}

/** @param {Range[]} ranges @param {Cell} p */
function selectionContainsIn(ranges, p) {
  return ranges.some((rg) => p.r >= rg.r0 && p.r <= rg.r1 && p.c >= rg.c0 && p.c <= rg.c1);
}

/**
 * Top-left cell shown in the window: the first row / column of the frozen panes, else the first fully visible
 * scrolled one.
 * @param {SheetView} view
 * @returns {Cell}
 */
function firstShownCell(view) {
  const g = /** @type {GridState} */ (G);
  const L = /** @type {Layout} */ (view.L);
  let r = 0;
  let c = 0;
  if (L.fr === 0 && view.index === g.sheet) {
    const y = virtualScrollTop();
    r = findIndex(L.rowTop, L.nRows, y);
    if (L.rowTop[r] < y - 0.5) r = stepRow(L, r, 1);
  }
  if (L.fc === 0 && view.index === g.sheet) {
    const x = g.dom.scroller.scrollLeft;
    c = findIndex(L.colLeft, L.nCols, x);
    if (L.colLeft[c] < x - 0.5) c = stepCol(L, c, 1);
  }
  return { r: visibleRow(L, r), c: visibleCol(L, c) };
}

/**
 * Shift+Space / Ctrl+Space: every row (column) the selection touches, keeping the active cell (Excel's EntireRow /
 * EntireColumn of all ranges).
 * @param {SheetView} view @param {'rows' | 'cols'} mode
 */
function selectEntire(view, mode) {
  const sel = view.sel;
  const ranges = sel.ranges.map((rg) => snapRange(view, mode === 'rows' ? { r0: rg.r0, r1: rg.r1, c0: 0, c1: view.maxC - 1 } : { r0: 0, r1: view.maxR - 1, c0: rg.c0, c1: rg.c1 }));
  setSelection(view, ranges, sel.active, { anchor: sel.anchor, cursor: sel.cursor, reveal: null });
}

/** The whole sheet; the active cell stays where it is (Excel). @param {SheetView} view */
function selectAll(view) {
  const active = view.sel.active;
  setSelection(view, [{ r0: 0, c0: 0, r1: view.maxR - 1, c1: view.maxC - 1 }], active, { anchor: active, cursor: active, reveal: null });
}

/** @param {SheetView} view @param {number} r @param {number} c */
function selectionContains(view, r, c) {
  return view.sel.ranges.some((rg) => r >= rg.r0 && r <= rg.r1 && c >= rg.c0 && c <= rg.c1);
}

/** Address text for the name box. @param {SheetView} view */
function selectionLabel(view) {
  const sel = view.sel;
  const a = sel.active;
  const activeAddr = colName(a.c) + (a.r + 1);
  if (sel.ranges.length !== 1) return activeAddr;
  const rg = sel.ranges[0];
  const fullRows = isFullRows(view, rg);
  const fullCols = isFullCols(view, rg);
  if (fullRows && fullCols) return activeAddr;
  if (fullRows) return `${rg.r0 + 1}:${rg.r1 + 1}`;
  if (fullCols) return `${colName(rg.c0)}:${colName(rg.c1)}`;
  const area = cellArea(view, a.r, a.c);
  if (rg.r0 === area.r0 && rg.r1 === area.r1 && rg.c0 === area.c0 && rg.c1 === area.c1) return activeAddr;
  return `${colName(rg.c0)}${rg.r0 + 1}:${colName(rg.c1)}${rg.r1 + 1}`;
}

/**
 * Scrolls so that the cell (its merge) is visible below/right of the frozen panes.
 * @param {SheetView} view @param {number} r @param {number} c
 */
function scrollCellIntoView(view, r, c) {
  const g = /** @type {GridState} */ (G);
  const L = view.L;
  if (!L) return;
  const area = cellArea(view, clamp(r, 0, L.nRows - 1), clamp(c, 0, L.nCols - 1));
  const vy = virtualScrollTop();
  const sl = g.dom.scroller.scrollLeft;
  let top;
  let left;
  if (area.r1 >= L.fr) {
    const r0 = Math.max(area.r0, L.fr);
    const y0 = L.rowTop[r0] - L.rowTop[L.fr];
    const y1 = L.rowTop[Math.min(area.r1, L.nRows - 1) + 1] - L.rowTop[L.fr];
    const visH = Math.max(1, g.viewH - L.A);
    if (y0 < vy) top = y0;
    else if (y1 > vy + visH) top = Math.min(y0, y1 - visH);
  }
  if (area.c1 >= L.fc) {
    const c0 = Math.max(area.c0, L.fc);
    const x0 = L.colLeft[c0] - L.colLeft[L.fc];
    const x1 = L.colLeft[Math.min(area.c1, L.nCols - 1) + 1] - L.colLeft[L.fc];
    const visW = Math.max(1, g.viewW - L.B);
    if (x0 < sl) left = x0;
    else if (x1 > sl + visW) left = Math.min(x0, x1 - visW);
  }
  if (top !== undefined || left !== undefined) setVirtualScroll(view, top, left);
}

/** Right-to-left sheet: the whole scroller is mirrored (see applyLayout). */
function isRtl() {
  return !!(G && G.sheet >= 0 && activeView().L?.rtl);
}

/**
 * Scroller-relative layout x of a viewport x (mirrored for right-to-left sheets).
 * @param {DOMRect} rect scroller bounding rect @param {number} clientX
 */
function scrollerX(rect, clientX) {
  return isRtl() ? rect.right - clientX : clientX - rect.left;
}

/**
 * Viewport x of a scroller-relative layout x (inverse of scrollerX).
 * @param {DOMRect} rect @param {number} x
 */
function clientXOf(rect, x) {
  return isRtl() ? rect.right - x : rect.left + x;
}

/**
 * Converts a point in scroller coordinates to a grid position.
 * @param {number} vx @param {number} vy
 */
function hitTest(vx, vy) {
  const g = /** @type {GridState} */ (G);
  const view = activeView();
  const L = /** @type {Layout} */ (view.L);
  const cx = vx < L.B ? vx : vx + g.dom.scroller.scrollLeft;
  const cy = vy < L.A ? vy : vy + virtualScrollTop();
  const c = findIndex(L.colLeft, L.nCols, cx - L.hdrW);
  const r = findIndex(L.rowTop, L.nRows, cy - L.hdrH);
  const inColHdr = vy < L.hdrH;
  const inRowHdr = vx < L.hdrW;
  /** @type {'corner' | 'colhdr' | 'rowhdr' | 'cell'} */
  const area = inColHdr && inRowHdr ? 'corner' : inColHdr ? 'colhdr' : inRowHdr ? 'rowhdr' : 'cell';
  return { area, r: visibleRow(L, r), c: visibleCol(L, c) };
}

/** @param {MouseEvent} e */
function onGridMouseDown(e) {
  if (!G) return;
  const sc = G.dom.scroller;
  const rect = sc.getBoundingClientRect();
  const vx = scrollerX(rect, e.clientX);
  const vy = e.clientY - rect.top;
  if (vx >= sc.clientWidth || vy >= sc.clientHeight || vx < 0 || vy < 0) return; // scrollbars
  hoverReset();
  closeMenu();
  G.keyNav = false;
  drawnPoint = movePending();
  if (resizeMouseDown(e, vx, vy)) return; // (0.2.2) a row / column edge (RESIZE)
  const view = activeView();
  const hit = hitTest(vx, vy);
  if (e.button === 2) {
    // Right click keeps a selection that contains the cell (context menu acts on it), else selects the cell.
    if (hit.area === 'cell' && !selectionContains(view, hit.r, hit.c)) selectCell(view, hit.r, hit.c);
    sc.focus({ preventScroll: true });
    return;
  }
  if (e.button !== 0) return;
  e.preventDefault();
  sc.focus({ preventScroll: true });
  const additive = e.ctrlKey || e.metaKey;
  switch (hit.area) {
    case 'corner':
      selectAll(view);
      return;
    // Shift+click extends the last range only (earlier Ctrl+click ranges stay, like Excel).
    case 'colhdr':
      if (e.shiftKey) selectLines(view, 'cols', view.sel.anchor.c, hit.c, 'last', view.sel.anchor.c);
      else selectLines(view, 'cols', hit.c, hit.c, additive);
      startDrag('cols', e, e.shiftKey ? view.sel.anchor.c : hit.c);
      return;
    case 'rowhdr':
      if (e.shiftKey) selectLines(view, 'rows', view.sel.anchor.r, hit.r, 'last', view.sel.anchor.r);
      else selectLines(view, 'rows', hit.r, hit.r, additive);
      startDrag('rows', e, e.shiftKey ? view.sel.anchor.r : hit.r);
      return;
    default: {
      const m = masterOf(view, hit.r, hit.c);
      if (additive && !e.shiftKey) {
        const cell = cellAt(view, m.r, m.c);
        if (cell && cell.link) {
          // The second press of a Ctrl+double-click does not follow the link again.
          if (e.detail < 2) openLink(cell.link);
          return;
        }
        if (selectionContains(view, hit.r, hit.c)) {
          // Ctrl+click on a selected cell deselects it; dragging on deselects the cells passed over (Excel 365).
          const base = view.sel;
          startDrag('deselect', e, 0, { from: m, base });
          deselectCells(view, base, cellArea(view, m.r, m.c));
          return;
        }
      }
      if (e.shiftKey) extendSelection(view, hit.r, hit.c, false);
      else selectCell(view, hit.r, hit.c, additive);
      startDrag('cells', e, 0);
    }
  }
}

/**
 * @param {'cells' | 'rows' | 'cols' | 'deselect'} mode @param {MouseEvent} e @param {number} anchor
 * @param {{ from: Cell, base: Selection }} [deselect]  mode 'deselect': the Ctrl+clicked cell and the selection before
 */
function startDrag(mode, e, anchor, deselect) {
  if (!G) return;
  // `last` = header index already applied (the mousedown handler selected up to the clicked header).
  const view = activeView();
  const L = /** @type {Layout} */ (view.L);
  const last = mode === 'rows' ? view.sel.cursor.r : mode === 'cols' ? view.sel.cursor.c : -1;
  const from = deselect ? deselect.from : view.sel.anchor;
  const frozenR = mode === 'cols' || (mode === 'rows' ? anchor : from.r) < L.fr;
  const frozenC = mode === 'rows' || (mode === 'cols' ? anchor : from.c) < L.fc;
  G.drag = { mode, x: e.clientX, y: e.clientY, raf: 0, anchor, last, frozenR, frozenC, deselect: deselect ? { ...deselect, to: deselect.from } : undefined };
}

/**
 * Upper-left limits of the pointer while dragging: a drag that started in the scrolling area stops at the frozen
 * panes' edge while the sheet can still scroll back (autoScrollStep scrolls instead), like Excel.
 * @param {NonNullable<GridState['drag']>} d @param {Layout} L
 */
function dragMin(d, L) {
  const sc = /** @type {GridState} */ (G).dom.scroller;
  return { x: !d.frozenC && sc.scrollLeft > 0 ? L.B : L.hdrW, y: !d.frozenR && sc.scrollTop > 0 ? L.A : L.hdrH };
}

/** @param {MouseEvent} e */
function onWindowMouseMove(e) {
  if (!G || !G.drag) return;
  if (!(e.buttons & 1)) {
    onWindowMouseUp();
    return;
  }
  G.drag.x = e.clientX;
  G.drag.y = e.clientY;
  dragUpdate();
  if (!G.drag.raf) G.drag.raf = requestAnimationFrame(autoScrollStep);
}

function onWindowMouseUp() {
  if (!G || !G.drag) return;
  if (G.drag.raf) cancelAnimationFrame(G.drag.raf);
  G.drag = null;
}

/** Updates the dragged selection from the last pointer position (clamped into the grid). */
function dragUpdate() {
  const g = /** @type {GridState} */ (G);
  const d = g.drag;
  if (!d) return;
  const sc = g.dom.scroller;
  const view = activeView();
  const L = /** @type {Layout} */ (view.L);
  const rect = sc.getBoundingClientRect();
  const min = dragMin(d, L);
  const vx = clamp(scrollerX(rect, d.x), min.x, Math.max(min.x, sc.clientWidth - 1));
  const vy = clamp(d.y - rect.top, min.y, Math.max(min.y, sc.clientHeight - 1));
  const hit = hitTest(vx, vy);
  if (d.mode === 'rows' || d.mode === 'cols') {
    // Whole rows / columns from the drag anchor to the hovered header (updated only when it changes); merged cells do
    // not widen them (selectLines).
    const rows = d.mode === 'rows';
    const at = rows ? hit.r : hit.c;
    if (at === d.last) return;
    d.last = at;
    const lo = Math.min(d.anchor, at);
    const hi = Math.max(d.anchor, at);
    /** @type {Range} */
    const rg = rows ? { r0: lo, r1: hi, c0: 0, c1: view.maxC - 1 } : { r0: 0, r1: view.maxR - 1, c0: lo, c1: hi };
    const sel = view.sel;
    view.sel = { ranges: [...sel.ranges.slice(0, -1), rg], active: sel.active, anchor: sel.anchor, cursor: rows ? { r: at, c: 0 } : { r: 0, c: at } };
    selectionChanged(view, null);
  } else if (d.deselect) {
    // Ctrl+drag from a selected cell: the rectangle from it to the hovered cell is taken out of the first selection.
    const ds = d.deselect;
    if (hit.r === ds.to.r && hit.c === ds.to.c) return;
    ds.to = { r: hit.r, c: hit.c };
    deselectCells(view, ds.base, snapRange(view, rangeOf(ds.from, hit)));
  } else if (hit.r !== view.sel.cursor.r || hit.c !== view.sel.cursor.c) {
    extendSelection(view, hit.r, hit.c, false);
  }
}

/** Scrolls while the pointer is dragged beyond the grid edges. */
function autoScrollStep() {
  const g = G;
  if (!g || !g.drag) return;
  const d = g.drag;
  d.raf = 0;
  const sc = g.dom.scroller;
  const L = /** @type {Layout} */ (activeView().L);
  const rect = sc.getBoundingClientRect();
  const vx = scrollerX(rect, d.x);
  const vy = d.y - rect.top;
  const min = dragMin(d, L);
  let dx = 0;
  let dy = 0;
  if (d.mode !== 'rows') {
    if (vx > sc.clientWidth) dx = vx - sc.clientWidth;
    else if (vx < min.x && sc.scrollLeft > 0) dx = vx - min.x;
  }
  if (d.mode !== 'cols') {
    if (vy > sc.clientHeight) dy = vy - sc.clientHeight;
    else if (vy < min.y && sc.scrollTop > 0) dy = vy - min.y;
  }
  if (!dx && !dy) return;
  const speed = (/** @type {number} */ v) => Math.sign(v) * Math.min(80, 4 + Math.abs(v) * 0.6);
  if (dx) sc.scrollLeft += speed(dx);
  if (dy) sc.scrollTop += speed(dy);
  dragUpdate();
  d.raf = requestAnimationFrame(autoScrollStep);
}

/** Tooltip for comments and hyperlinks. @param {MouseEvent} e */
function onGridHover(e) {
  if (!G || G.drag || e.buttons) return;
  const sc = G.dom.scroller;
  const rect = sc.getBoundingClientRect();
  const vx = scrollerX(rect, e.clientX);
  const vy = e.clientY - rect.top;
  const L = /** @type {Layout} */ (activeView().L);
  resizeHover(vx, vy); // (0.2.2) the resize cursor on a row / column edge (RESIZE)
  if (vx < L.hdrW || vy < L.hdrH || vx >= sc.clientWidth || vy >= sc.clientHeight) {
    hoverReset();
    return;
  }
  const view = activeView();
  const hit = hitTest(vx, vy);
  const m = masterOf(view, hit.r, hit.c);
  const key = `${view.index}:${m.r}:${m.c}`;
  if (key === G.hover.key) return;
  hoverReset();
  G.hover.key = key;
  const cell = cellAt(view, m.r, m.c);
  if (!cell || (!cell.note && !cell.link)) return;
  G.hover.timer = setTimeout(() => showCellTooltip(view, m.r, m.c, cell), TOOLTIP_DELAY_MS);
}

function hoverReset() {
  if (!G) return;
  if (G.hover.timer !== undefined) clearTimeout(G.hover.timer);
  G.hover.timer = undefined;
  G.hover.key = '';
  hideTooltip();
}

/** @param {SheetView} view @param {number} r @param {number} c @param {CellData} cell */
function showCellTooltip(view, r, c, cell) {
  if (!G || G.sheet !== view.index) return;
  const L = /** @type {Layout} */ (view.L);
  const tip = G.dom.tooltip;
  /** @type {HTMLElement[]} */
  const parts = [];
  if (cell.note) parts.push(h('div', { class: 'fv-tip-note' }, cell.note));
  if (cell.link) {
    const mod = IS_MAC ? 'Cmd' : 'Ctrl';
    parts.push(
      h(
        'div',
        { class: 'fv-tip-link' },
        h('span', { class: 'fv-tip-href' }, linkTarget(cell.link)),
        h('span', { class: 'fv-tip-hint' }, `${mod}+Click or ${mod}+Enter to follow link`),
      ),
    );
  }
  tip.replaceChildren(...parts);
  tip.hidden = false;
  const area = cellArea(view, r, c);
  const sc = G.dom.scroller;
  const rect = sc.getBoundingClientRect();
  const x0 = L.hdrW + L.colLeft[area.c0] - (area.c0 >= L.fc ? sc.scrollLeft : 0);
  const x1 = L.hdrW + L.colLeft[Math.min(area.c1, L.nCols - 1) + 1] - (area.c0 >= L.fc ? sc.scrollLeft : 0);
  const y0 = L.hdrH + L.rowTop[area.r0] - (area.r0 >= L.fr ? virtualScrollTop() : 0);
  const tw = tip.offsetWidth;
  const th = tip.offsetHeight;
  // Visual edges of the cell (the scroller is mirrored for right-to-left sheets).
  const a = clientXOf(rect, x0);
  const b = clientXOf(rect, x1);
  let left = Math.max(a, b) + 6;
  if (left + tw > window.innerWidth - 4) left = Math.max(4, Math.min(a, b) - tw - 6);
  const top = clamp(rect.top + y0, 4, Math.max(4, window.innerHeight - th - 4));
  tip.style.left = `${left}px`;
  tip.style.top = `${top}px`;
}

function hideTooltip() {
  if (G && !G.dom.tooltip.hidden) G.dom.tooltip.hidden = true;
}

/** Ctrl/Cmd held: hyperlinks show a pointer cursor. @param {KeyboardEvent | null} e @param {boolean} down */
function trackModifier(e, down) {
  if (!G) return;
  const on = e ? (e.key === 'Control' || e.key === 'Meta' ? down : e.ctrlKey || e.metaKey) : false;
  root.classList.toggle('fv-ctrl', on);
}

/**
 * Ctrl+wheel zooms the sheet. On mirrored (right-to-left) sheets horizontal wheel/trackpad deltas are
 * applied by hand so content follows the gesture instead of moving the opposite way.
 * @param {WheelEvent} e
 */
function onGridWheel(e) {
  if (!G) return;
  if (!e.ctrlKey) {
    if (isRtl() && e.deltaX) {
      e.preventDefault();
      const unit = e.deltaMode === 1 ? 16 : e.deltaMode === 2 ? G.viewH : 1;
      const sc = G.dom.scroller;
      sc.scrollLeft -= e.deltaX * unit;
      sc.scrollTop += e.deltaY * unit;
    }
    return;
  }
  e.preventDefault();
  const now = performance.now();
  if (now - G.zoomWheelAt < 60) return;
  G.zoomWheelAt = now;
  const view = activeView();
  setZoom(view.zoom + (e.deltaY < 0 ? WHEEL_ZOOM_STEP : -WHEEL_ZOOM_STEP));
}

/**
 * Changes the active sheet's zoom keeping the top-left visible cell in place.
 * @param {number} zoom
 */
function setZoom(zoom) {
  if (!G) return;
  const view = activeView();
  zoom = clamp(Math.round(zoom), MIN_ZOOM, MAX_ZOOM);
  if (zoom === view.zoom || !view.L) return;
  closeCellBox('zoom');
  const L = view.L;
  const vy = virtualScrollTop();
  const sl = G.dom.scroller.scrollLeft;
  const topRow = findIndex(L.rowTop, L.nRows, L.rowTop[L.fr] + vy);
  const leftCol = findIndex(L.colLeft, L.nCols, L.colLeft[L.fc] + sl);
  view.zoom = zoom;
  applyLayout(view);
  const L2 = /** @type {Layout} */ (view.L);
  setVirtualScroll(view, Math.max(0, L2.rowTop[Math.min(topRow, L2.nRows - 1)] - L2.rowTop[L2.fr]), Math.max(0, L2.colLeft[Math.min(leftCol, L2.nCols - 1)] - L2.colLeft[L2.fc]));
  G.selVersion++;
  updateZoomLabel();
  saveGridState();
  scheduleRender();
}

/**
 * Screen-reader view of the active cell: the gridcell named by the grid's aria-activedescendant gets the address,
 * text and selection, its description the note and link target. Its id alternates so that every move is announced.
 * After keyboard navigation the note / link tooltip of the active cell is shown too (the mouse gets it on hover).
 */
const announceActive = debounce(() => {
  if (!G || G.sheet < 0) return;
  const view = activeView();
  const d = G.dom;
  const a = view.sel.active;
  const cell = cellAt(view, a.r, a.c);
  const text = displayText(cell);
  const addr = colName(a.c) + (a.r + 1);
  const label = selectionLabel(view);
  /** @type {string[]} */
  const desc = [];
  if (cell?.note) desc.push(`Note: ${cell.note}`);
  if (cell?.link) desc.push(`Link: ${linkTarget(cell.link)}, ${IS_MAC ? 'Cmd' : 'Ctrl'}+Enter to follow`);
  if (columnFilter(view, a.c)) desc.push(`Column ${colName(a.c)} is filtered`);
  d.ariaDesc.textContent = desc.join('. ');
  d.ariaRow.setAttribute('aria-rowindex', String(a.r + 1));
  d.ariaCell.setAttribute('aria-colindex', String(a.c + 1));
  d.ariaCell.setAttribute('aria-label', `${addr}${text ? ', ' + text : ''}${label !== addr ? `, selected ${label}` : ''}`);
  d.ariaCell.textContent = text;
  d.ariaCell.dataset.loaded = String(cell !== undefined);
  d.ariaCell.id = d.ariaCell.id === 'fv-grid-cell-0' ? 'fv-grid-cell-1' : 'fv-grid-cell-0';
  d.scroller.setAttribute('aria-activedescendant', d.ariaCell.id);
  if (G.keyNav && cell && (cell.note || cell.link) && document.activeElement === d.scroller) showCellTooltip(view, a.r, a.c, cell);
}, 150);

// ----- KEYBOARD -----

/** @param {KeyboardEvent} e */
function onGridKeyDown(e) {
  if (!G || e.isComposing) return;
  // From <body>: onLostFocusKeyDown gave the grid its focus back.
  if (e.target !== G.dom.scroller && !(e.target === document.body && document.activeElement === G.dom.scroller)) return;
  const view = activeView();
  const L = view.L;
  if (!L || holdKey(e)) return;
  const ctrl = e.ctrlKey || e.metaKey;
  const shift = e.shiftKey;
  // An edit of this panel is in flight (or queued): VS Code's undo would hit the edit BEFORE it, so Ctrl+Z / Ctrl+Y are
  // held back and sent as a command behind the edits (D-067). Ctrl+S is held back the same way, so the file has every edit.
  if (G.inFlightEdit && ctrl && !e.altKey) {
    const k = e.key.toLowerCase();
    if (k === 'z' || k === 'y' || (k === 's' && !shift)) {
      e.preventDefault();
      e.stopPropagation();
      sendCommand(k === 's' ? 'save' : k === 'y' || shift ? 'redo' : 'undo');
      return;
    }
  }
  // Typing starts an edit with the typed character. An IME or dead key opens the box empty and the browser types into it.
  if (isCellEditable()) {
    const typed = editStartKey(e);
    if (typed !== null) {
      const m = masterOf(view, view.sel.active.r, view.sel.active.c);
      if (typed !== '') e.preventDefault();
      e.stopPropagation();
      openCellBox(view, m.r, m.c, { mode: 'replace', text: typed });
      return;
    }
  } else if (editStartKey(e)) {
    sayReadOnly();
  }
  // (0.2.2) Alt+Down: the column filter (Excel's AutoFilter key)
  if (e.key === 'ArrowDown' && e.altKey && !ctrl && !shift && openFilter(view, view.sel.active.c)) {
    e.preventDefault();
    e.stopPropagation();
    return;
  }
  switch (e.key) {
    case 'ArrowUp':
      moveSelection(view, -1, 0, shift, ctrl);
      break;
    case 'ArrowDown':
      moveSelection(view, 1, 0, shift, ctrl);
      break;
    // Left/right are visual: on a right-to-left sheet column A is on the right.
    case 'ArrowLeft':
      moveSelection(view, 0, L.rtl ? 1 : -1, shift, ctrl);
      break;
    case 'ArrowRight':
      moveSelection(view, 0, L.rtl ? -1 : 1, shift, ctrl);
      break;
    case 'Tab':
      if (ctrl || e.altKey) return;
      cycleInSelection(view, 'row', shift ? -1 : 1);
      break;
    case 'Enter': {
      if (e.altKey) return;
      if (!ctrl) {
        cycleInSelection(view, 'col', shift ? -1 : 1);
        break;
      }
      // Ctrl+Enter follows the active cell's hyperlink: the keyboard twin of Ctrl+Click.
      const a = view.sel.active;
      const cell = cellAt(view, a.r, a.c);
      if (shift || !cell || !cell.link) return;
      openLink(cell.link);
      break;
    }
    case 'Home': {
      const target = ctrl ? { r: visibleRow(L, L.fr), c: visibleCol(L, L.fc) } : { r: (shift ? view.sel.cursor : view.sel.active).r, c: visibleCol(L, L.fc) };
      jumpTo(view, target, shift);
      break;
    }
    case 'End':
      if (!ctrl) return;
      jumpTo(view, { r: visibleRow(L, Math.max(0, view.meta.rowCount - 1)), c: visibleCol(L, Math.max(0, view.meta.colCount - 1)) }, shift);
      break;
    case 'PageDown':
    case 'PageUp':
      if (ctrl) {
        if (!switchSheet(e.key === 'PageDown' ? 1 : -1)) return;
        break;
      }
      pageMove(view, e.key === 'PageDown' ? 1 : -1, shift, e.altKey);
      break;
    case ' ':
      if (shift && !ctrl) selectEntire(view, 'rows');
      else if (ctrl && !shift) selectEntire(view, 'cols');
      else if (ctrl && shift) selectRegionOrAll(view);
      else return;
      break;
    case 'Escape':
      hoverReset();
      markCopied(null);
      closeMenu();
      return;
    case 'F2': {
      // Excel's F2 edits the active cell in place, caret at the end of the text (a read-only grid: the read-only box).
      if (ctrl || shift || e.altKey) return;
      const m = masterOf(view, view.sel.active.r, view.sel.active.c);
      openCellBox(view, m.r, m.c, { mode: 'edit', caretAtEnd: true });
      break;
    }
    case 'ContextMenu':
      if (!openContextMenuAtActive(view)) return;
      break;
    case 'F10':
      if (!shift || ctrl || e.altKey || !openContextMenuAtActive(view)) return;
      break;
    case 'Delete':
      if (!ctrl && !e.altKey && !canClear()) sayReadOnly();
      if (ctrl || e.altKey || !canClear()) return;
      clearSelectionContents(view);
      break;
    case 'Backspace':
      // An editable grid: Backspace clears like Delete. Ctrl+Backspace scrolls the active cell into view; Shift+Backspace
      // keeps only the active cell selected (Excel).
      if (!ctrl && !shift && !e.altKey && canClear()) {
        clearSelectionContents(view);
        break;
      }
      if (!ctrl && !shift && !e.altKey) sayReadOnly();
      if (e.altKey || ctrl === shift) return;
      if (ctrl) scrollCellIntoView(view, view.sel.active.r, view.sel.active.c);
      else selectCell(view, view.sel.active.r, view.sel.active.c);
      break;
    default: {
      const k = e.key.toLowerCase();
      if (ctrl && !e.altKey && k === 'a') selectRegionOrAll(view);
      else if (ctrl && !e.altKey && !shift && k === 'c') copySelectionFromKeyboard();
      else if (ctrl && !e.altKey && !shift && k === 'x' && isCellEditable()) {
        // Cut is not in 0.2.0 (D-044): nothing is removed, and the key does not reach VS Code's own cut.
        setStatusMessage('Cut is not available; use Copy and Delete.', 'info');
        e.preventDefault();
        e.stopPropagation();
        return;
      } else if (ctrl && !e.altKey && !shift && e.key === '.') nextCorner(view);
      else if (ctrl && !e.altKey && !shift && (k === 'b' || k === 'i' || k === 'u') && toolbarShortcut(view, k)) {
        // (0.2.2) bold / italic / underline (TOOLBAR)
      } else return;
    }
  }
  // The previous cell's tooltip goes; announceActive shows the new active cell's note / link (keyboard users get
  // no hover).
  G.keyNav = true;
  hoverReset();
  e.preventDefault();
  e.stopPropagation();
}

/**
 * Keys that work wherever the focus is in the grid view (the grid's own handler runs first and stops what it
 * handles): F6 / Shift+F6 move between the view's regions like Excel's F6 (past the first / last region the key is
 * left to VS Code, whose F6 moves on to the next workbench part), Ctrl+G goes to the name box (Excel's Go To),
 * Ctrl+PageUp / PageDown switch sheets, Ctrl+A selects no page text.
 * @param {KeyboardEvent} e
 */
function onGridAppKeyDown(e) {
  if (!G || G.sheet < 0 || e.defaultPrevented || e.isComposing) return;
  const ctrl = e.ctrlKey || e.metaKey;
  if (ctrl && !e.altKey && ['z', 'y'].includes(e.key.toLowerCase()) && /** @type {HTMLElement} */ (e.target).closest('input, textarea, [aria-modal="true"]')) {
    e.stopPropagation(); // the browser undoes the typing; VS Code would undo the document behind the box (D-026)
    return;
  }
  if (e.key === 'F6' && !ctrl && !e.altKey) {
    if (!focusRegion(e.shiftKey ? -1 : 1)) return;
  } else if (ctrl && !e.altKey && !e.shiftKey && e.key.toLowerCase() === 'g') {
    closeMenu();
    G.dom.nameBox.focus();
  } else if (ctrl && !e.altKey && !e.shiftKey && (e.key === 'PageDown' || e.key === 'PageUp')) {
    const focus = document.activeElement;
    const inTabs = !!focus && G.dom.tabBar.contains(focus);
    if (focus?.closest('[aria-modal="true"]')) {
      e.preventDefault(); // a dialog belongs to the sheet it was opened on
      e.stopPropagation();
      return;
    }
    if (!switchSheet(e.key === 'PageDown' ? 1 : -1)) return;
    // The tab strip was rebuilt: keep the focus on the (new) active tab; from the menu, go back to the grid.
    if (inTabs) /** @type {HTMLElement | null} */ (G.dom.tabStrip.querySelector('.fv-tab-active'))?.focus();
    else if (!focus || focus === document.body || !focus.isConnected) G.dom.scroller.focus({ preventScroll: true });
  } else if (ctrl && !e.altKey && !e.shiftKey && (e.key.toLowerCase() === 'f' || e.key.toLowerCase() === 'h')) {
    // Find and Replace (csv): Ctrl+F / Ctrl+H. Not while the cell editor is open (its text is being typed).
    if (G.cellBox || !openFindBar(e.key.toLowerCase() === 'h')) return;
  } else if (e.key === 'F3' && !ctrl && !e.altKey) {
    if (G.cellBox || !findStep(e.shiftKey ? 'prev' : 'next')) return;
  } else if (ctrl && !e.altKey && !e.shiftKey && e.key.toLowerCase() === 'a') {
    // On a tab, a bar button or the menu, select-all would highlight the whole view's text (the browser's, or VS
    // Code's run on the page): nothing to select there. A text box selects its own text, here: VS Code's select-all
    // would come late and select what the user typed after the key, so the next character would replace it.
    const t = /** @type {HTMLElement} */ (e.target);
    if (t instanceof HTMLInputElement || t instanceof HTMLTextAreaElement) t.select();
  } else return;
  e.preventDefault();
  e.stopPropagation();
}

/**
 * A key pressed while the focus is lost on <body> (VS Code's context menu or the workbench took it, see
 * wireGridEvents; or the focused element went away): the grid takes the focus back and handles the key, so the
 * keyboard goes on working where it left off. When the cell text box had the focus, the box takes it back.
 * @param {KeyboardEvent} e
 */
function onLostFocusKeyDown(e) {
  if (!G || G.sheet < 0 || e.target !== document.body || e.defaultPrevented) return;
  const box = G.cellBox;
  if (box && G.lostFocus === box.el) {
    box.menu = false;
    box.el.focus({ preventScroll: true });
    return;
  }
  G.dom.scroller.focus({ preventScroll: true });
  onGridKeyDown(e);
  if (!e.defaultPrevented) onGridAppKeyDown(e);
}

/** The frame got the focus back: the grid / cell text box that lost it to <body> takes it again. */
function restoreLostFocus() {
  const el = G?.lostFocus;
  const focus = document.activeElement;
  if (!G || !el || !el.isConnected || (focus && focus !== document.body)) return;
  if (G.cellBox?.el === el) G.cellBox.menu = false;
  el.focus({ preventScroll: true });
}

/**
 * Moves the focus to the next / previous region of the grid view: banner, formula bar (name box), grid, sheet tabs,
 * status bar. Lost focus (<body>) counts as the grid. Returns false at either end.
 * @param {number} dir
 */
function focusRegion(dir) {
  const d = /** @type {GridState} */ (G).dom;
  /** @type {[HTMLElement | null, HTMLElement | null][]} region container, element that takes the focus */
  const all = [
    [d.banner?.isConnected ? d.banner : null, d.banner?.querySelector('button') ?? null],
    [d.toolbar.hidden ? null : d.toolbar, toolbarFocusTarget()],
    [d.formulaBar, d.nameBox],
    [findUi && findUi.el.isConnected && !findUi.el.hidden ? findUi.el : null, findUi ? findUi.find : null],
    [d.scroller, d.scroller],
    [d.tabBar.hidden ? null : d.tabBar, d.tabStrip.querySelector('.fv-tab-active') ?? d.tabStrip.querySelector('.fv-tab')],
    [d.statusBar, d.statusBar.querySelector('button')],
  ];
  const regions = all.filter((x) => x[0] && x[1]);
  // The cell text box belongs to the grid region.
  const cellBox = /** @type {GridState} */ (G).cellBox;
  const focus = cellBox && document.activeElement === cellBox.el ? d.scroller : document.activeElement;
  let at = regions.findIndex(([box]) => !!focus && !!box && box.contains(focus));
  if (at < 0 && d.menu && focus && d.menu.contains(focus)) at = regions.findIndex(([box]) => box === d.tabBar);
  const next = at < 0 ? regions.findIndex(([box]) => box === d.scroller) : at + dir;
  if (next < 0 || next >= regions.length) return false;
  closeMenu();
  /** @type {HTMLElement} */ (regions[next][1]).focus({ preventScroll: true });
  return true;
}

/**
 * Arrow-key movement; shift extends from the anchor, ctrl jumps to the data edge (asking the host when the rows
 * on the way are not loaded).
 * @param {SheetView} view @param {number} dr @param {number} dc @param {boolean} extend @param {boolean} jump
 */
function moveSelection(view, dr, dc, extend, jump) {
  if (jump) {
    // The origin is read when the search runs: a queued Ctrl+Arrow continues from where the previous one landed.
    searchThen(
      () => {
        const from = moveOrigin(view, dr, dc, extend);
        return dataEdge(view, from.r, from.c, dr, dc);
      },
      (alive) => {
        const from = moveOrigin(view, dr, dc, extend);
        return dataEdgeAsync(view, from.r, from.c, dr, dc, alive);
      },
      (target) => moveTo(view, target, dr, dc, extend),
    );
    return;
  }
  const L = /** @type {Layout} */ (view.L);
  const from = moveOrigin(view, dr, dc, extend);
  moveTo(view, { r: dr ? stepRow(L, from.r, dr) : from.r, c: dc ? stepCol(L, from.c, dc) : from.c }, dr, dc, extend);
}

/**
 * Where an arrow key starts. Extending: the moving corner, or the far edge of the anchor's merged cell while the
 * range does not reach past it (else the first Shift+Arrow from a merged cell would land inside it). Moving: the
 * active cell, leaving a merged cell from its far edge on the row / column the cursor entered it (Excel).
 * @param {SheetView} view @param {number} dr @param {number} dc @param {boolean} extend
 * @returns {Cell}
 */
function moveOrigin(view, dr, dc, extend) {
  const sel = view.sel;
  if (extend) {
    const a = cellArea(view, sel.anchor.r, sel.anchor.c);
    let { r, c } = sel.cursor;
    if (dr && r >= a.r0 && r <= a.r1) r = dr > 0 ? a.r1 : a.r0;
    if (dc && c >= a.c0 && c <= a.c1) c = dc > 0 ? a.c1 : a.c0;
    return { r, c };
  }
  const area = cellArea(view, sel.active.r, sel.active.c);
  const at = selectionContainsIn([area], sel.cursor) ? sel.cursor : sel.active;
  return { r: dr > 0 ? area.r1 : dr < 0 ? area.r0 : at.r, c: dc > 0 ? area.c1 : dc < 0 ? area.c0 : at.c };
}

/**
 * Completes an arrow-key move to `target`.
 * @param {SheetView} view @param {Cell} target @param {number} dr @param {number} dc @param {boolean} extend
 */
function moveTo(view, target, dr, dc, extend) {
  const sel = view.sel;
  if (extend) {
    let rg = extendedRange(view, target);
    // When a merge grew the range past the cursor, continue from the range edge next time.
    const cursor = { r: target.r, c: target.c };
    if (dr > 0 && rg.r1 > cursor.r && cursor.r >= sel.anchor.r) cursor.r = rg.r1;
    if (dr < 0 && rg.r0 < cursor.r && cursor.r <= sel.anchor.r) cursor.r = rg.r0;
    if (dc > 0 && rg.c1 > cursor.c && cursor.c >= sel.anchor.c) cursor.c = rg.c1;
    if (dc < 0 && rg.c0 < cursor.c && cursor.c <= sel.anchor.c) cursor.c = rg.c0;
    rg = extendedRange(view, cursor);
    setSelection(view, sel.ranges.slice(0, -1).concat([rg]), sel.active, { anchor: sel.anchor, cursor, reveal: cursor });
  } else {
    // A merged cell becomes active through its top-left cell; the cursor remembers where the move arrived.
    const m = masterOf(view, target.r, target.c);
    setSelection(view, [cellArea(view, m.r, m.c)], m, { cursor: { r: target.r, c: target.c } });
  }
}

/**
 * Moves (or extends) to a cell.
 * @param {SheetView} view @param {Cell} target @param {boolean} extend
 */
function jumpTo(view, target, extend) {
  if (extend) {
    const sel = view.sel;
    setSelection(view, sel.ranges.slice(0, -1).concat([extendedRange(view, target)]), sel.active, { anchor: sel.anchor, cursor: target, reveal: target });
  } else selectCell(view, target.r, target.c);
}

// Keyboard searches that may need the host (Ctrl+Arrow, Ctrl+A over rows that are not loaded) run one at a time in
// key order, so pressing Ctrl+Down twice hops twice. A result is dropped when the selection changed meanwhile.
const searches = { chain: /** @type {Promise<void>} */ (Promise.resolve()), pending: 0 };
const SEARCHING = 'Searching…';
/** Thrown by a search whose result is no longer wanted (the selection changed): it stops asking the host. */
const SEARCH_STALE = new Error('The selection changed during the search.');
const SEARCH_UNKNOWN = new Error('The host could not count the cells of this big sheet.');

/**
 * Runs a keyboard search: `quick` answers from loaded rows (null = rows missing), else `slow` asks the host and
 * calls `alive()` before every request (it throws SEARCH_STALE once the result would be dropped).
 * @template T
 * @param {() => T | null} quick @param {(alive: () => void) => Promise<T>} slow @param {(result: T) => void} apply
 */
function searchThen(quick, slow, apply) {
  const grid = G;
  if (!grid) return;
  if (!searches.pending) {
    const result = quick();
    if (result !== null) {
      apply(result);
      return;
    }
  }
  searches.pending++;
  searches.chain = searches.chain
    .then(async () => {
      if (G !== grid) return;
      const seq = grid.selVersion;
      const sheet = grid.sheet;
      const current = () => G === grid && grid.selVersion === seq && grid.sheet === sheet;
      const alive = () => {
        if (!current()) throw SEARCH_STALE;
      };
      const busy = setTimeout(() => G === grid && setStatusMessage(SEARCHING, 'info', 0), 400);
      try {
        const result = quick() ?? (await slow(alive));
        if (current()) apply(result);
      } finally {
        clearTimeout(busy);
        if (G === grid && grid.dom.statusMsg.textContent === SEARCHING) setStatusMessage('', 'info');
      }
    })
    // Superseded, or the data changed under the search (reload, edit): the key press is dropped.
    .catch((err) => {
      if (err === SEARCH_UNKNOWN) setStatusMessage('This sheet is too big to jump to the end of the data here. Use the scroll bar, or Page Down.', 'info');
      else if (err !== SEARCH_STALE) log('warn', `Keyboard search stopped: ${errorDetail(err)}`);
    })
    .finally(() => {
      searches.pending--;
    });
}

/** Non-empty for Ctrl+Arrow / Ctrl+A: any value, or a formula even when its result is "" (Excel). @param {CellData | null | undefined} cell */
function isFilled(cell) {
  return !!cell && (!isEmptyCell(cell) || (!!cell.f && cell.t !== 'z'));
}

/** @param {Range} a @param {Range} b */
function sameRange(a, b) {
  return a.r0 === b.r0 && a.c0 === b.c0 && a.r1 === b.r1 && a.c1 === b.c1;
}

/**
 * Excel's Ctrl+Arrow (Range.End): from a non-empty cell whose neighbour is non-empty → the last non-empty cell of the
 * run; otherwise → the next non-empty cell; none → the edge of the sheet (row 1,048,576 / column XFD). Hidden rows
 * and columns are skipped. Answers from loaded rows; null when a row it needs is not loaded (dataEdgeAsync).
 * @param {SheetView} view @param {number} r @param {number} c @param {number} dr @param {number} dc
 * @param {(r: number) => RowData | null | undefined} [rowOf]  row source (default: the row cache)
 * @returns {Cell | null}
 */
function dataEdge(view, r, c, dr, dc, rowOf = (x) => getRow(view.index, x)) {
  const L = /** @type {Layout} */ (view.L);
  const sm = view.meta;
  const step = (/** @type {Cell} */ p) => ({ r: dr ? stepRow(L, p.r, dr) : p.r, c: dc ? stepCol(L, p.c, dc) : p.c });
  const same = (/** @type {Cell} */ a, /** @type {Cell} */ b) => a.r === b.r && a.c === b.c;
  /** @returns {boolean | undefined} */
  const filled = (/** @type {Cell} */ p) => {
    if (p.r >= sm.rowCount || p.c >= sm.colCount) return false;
    const row = rowOf(p.r);
    if (row === undefined) return undefined;
    return isFilled(row ? findCell(row.cells, p.c) : null);
  };
  const edge = () => sheetEdge(view, r, c, dr, dc);
  // Nothing beyond the used range: straight to the edge of the sheet.
  if ((dr > 0 && r >= sm.rowCount - 1) || (dc > 0 && c >= sm.colCount - 1)) return edge();
  const cur = { r, c };
  const next = step(cur);
  if (same(next, cur)) return edge();
  const curFilled = filled(cur);
  const nextFilled = filled(next);
  if (curFilled === undefined || nextFilled === undefined) return null;
  if (curFilled && nextFilled) {
    for (let p = next; ; ) {
      const n2 = step(p);
      if (same(n2, p)) return p;
      const f = filled(n2);
      if (f === undefined) return null;
      if (!f) return p;
      p = n2;
    }
  }
  for (let p = next; ; ) {
    const f = filled(p);
    if (f === undefined) return null;
    if (f) return p;
    if ((dr > 0 && p.r >= sm.rowCount) || (dc > 0 && p.c >= sm.colCount)) return edge();
    const n2 = step(p);
    if (same(n2, p)) return edge();
    p = n2;
  }
}

/**
 * Last row / column of the sheet in the direction (first visible one going up / left).
 * @param {SheetView} view @param {number} r @param {number} c @param {number} dr @param {number} dc
 * @returns {Cell}
 */
function sheetEdge(view, r, c, dr, dc) {
  const L = /** @type {Layout} */ (view.L);
  if (dr > 0) return { r: view.maxR - 1, c };
  if (dr < 0) return { r: visibleRow(L, 0), c };
  if (dc > 0) return { r, c: view.maxC - 1 };
  return { r, c: visibleCol(L, 0) };
}

/**
 * dataEdge when rows on the way are not loaded. Left / right needs one row (fetched); up / down counts the column's
 * non-empty cells with the host and binary-searches the edge (about 20 requests for a million rows) instead of
 * loading the rows. Hidden rows are left out of the counted ranges, so they are skipped as in dataEdge.
 * @param {SheetView} view @param {number} r @param {number} c @param {number} dr @param {number} dc
 * @param {() => void} alive  throws when the search is superseded (checked before every request)
 * @returns {Promise<Cell>}
 */
async function dataEdgeAsync(view, r, c, dr, dc, alive) {
  if (dc) {
    alive();
    const rows = await fetchRows(view.index, r, r);
    return dataEdge(view, r, c, dr, dc, (x) => (x === r ? (rows.get(r) ?? null) : getRow(view.index, x))) ?? sheetEdge(view, r, c, dr, dc);
  }
  const L = /** @type {Layout} */ (view.L);
  const last = view.meta.rowCount - 1; // no data below
  const hidden = hiddenRows(view);
  /** Non-empty cells / visible rows of column c in rows [a, b]. */
  const span = (/** @type {number} */ a, /** @type {number} */ b) => columnSpan(hidden, a, b, c);
  const count = async (/** @type {number} */ a, /** @type {number} */ b) => {
    const s = span(a, b);
    if (!s.ranges.length) return 0;
    alive();
    return countCells(view.index, s.ranges);
  };
  const filled = async (/** @type {number} */ x) => x <= last && (await count(x, x)) > 0;
  const edge = sheetEdge(view, r, c, dr, 0);
  if (dr > 0) {
    if (r >= last) return edge;
    const next = stepRow(L, r, 1);
    if ((await filled(r)) && (await filled(next))) {
      // The run ends before the first visible empty row after `next` (or at the last visible row with data).
      if ((await count(next + 1, last)) === span(next + 1, last).visible) return { r: stepRow(L, last + 1, -1), c };
      let lo = next + 1;
      let hi = last;
      while (lo < hi) {
        const mid = (lo + hi) >> 1;
        if ((await count(next + 1, mid)) < span(next + 1, mid).visible) hi = mid;
        else lo = mid + 1;
      }
      return { r: stepRow(L, lo, -1), c };
    }
    if ((await count(r + 1, last)) === 0) return edge;
    let lo = r + 1;
    let hi = last;
    while (lo < hi) {
      const mid = (lo + hi) >> 1;
      if ((await count(r + 1, mid)) > 0) hi = mid;
      else lo = mid + 1;
    }
    return { r: lo, c };
  }
  const prev = stepRow(L, r, -1);
  if (prev === r) return edge;
  if ((await filled(r)) && (await filled(prev))) {
    // The run starts after the last visible empty row before `prev` (or at the first visible row).
    if (prev === 0 || (await count(0, prev - 1)) === span(0, prev - 1).visible) return edge;
    let lo = 0;
    let hi = prev - 1;
    while (lo < hi) {
      const mid = (lo + hi + 1) >> 1;
      if ((await count(mid, prev - 1)) < span(mid, prev - 1).visible) lo = mid;
      else hi = mid - 1;
    }
    return { r: stepRow(L, lo, 1), c };
  }
  if ((await count(0, r - 1)) === 0) return edge;
  let lo = 0;
  let hi = r - 1;
  while (lo < hi) {
    const mid = (lo + hi + 1) >> 1;
    if ((await count(mid, r - 1)) > 0) lo = mid;
    else hi = mid - 1;
  }
  return { r: lo, c };
}

/** Hidden (zero-height) rows of the view's layout, ascending. @param {SheetView} view */
function hiddenRows(view) {
  const L = /** @type {Layout} */ (view.L);
  /** @type {number[]} */
  const out = [];
  for (const key in view.meta.rows) {
    const r = Number(key);
    if (r >= 0 && r < L.nRows && rowHeight(L, r) === 0) out.push(r);
  }
  return out.sort((a, b) => a - b);
}

/**
 * Column c, rows [a, b] without the hidden rows: the ranges to count and the number of visible rows. Very many
 * hidden rows (more than the host takes ranges) fall back to the whole span.
 * @param {number[]} hidden ascending @param {number} a @param {number} b @param {number} c
 * @returns {{ ranges: Range[], visible: number }}
 */
function columnSpan(hidden, a, b, c) {
  if (a > b) return { ranges: [], visible: 0 };
  /** @type {Range[]} */
  const ranges = [];
  let start = a;
  let lo = 0;
  let hi = hidden.length;
  while (lo < hi) {
    const mid = (lo + hi) >> 1;
    if (hidden[mid] < a) lo = mid + 1;
    else hi = mid;
  }
  let skipped = 0;
  for (let i = lo; i < hidden.length && hidden[i] <= b; i++) {
    if (hidden[i] > start) ranges.push({ r0: start, r1: hidden[i] - 1, c0: c, c1: c });
    start = hidden[i] + 1;
    skipped++;
  }
  if (start <= b) ranges.push({ r0: start, r1: b, c0: c, c1: c });
  if (ranges.length > 1000) return { ranges: [{ r0: a, r1: b, c0: c, c1: c }], visible: b - a + 1 };
  return { ranges, visible: b - a + 1 - skipped };
}

/**
 * Tab / Enter inside a selection of more than one cell: the active cell walks through the range (row by row for
 * Tab, column by column for Enter, backwards with Shift) and on into the next range of a multi-range selection,
 * like Excel. A single cell moves right / down instead.
 * @param {SheetView} view @param {'row' | 'col'} major @param {number} delta
 */
function cycleInSelection(view, major, delta) {
  const L = /** @type {Layout} */ (view.L);
  const sel = view.sel;
  const area = cellArea(view, sel.active.r, sel.active.c);
  if (sel.ranges.length === 1 && sameRange(sel.ranges[0], area)) {
    moveSelection(view, major === 'col' ? delta : 0, major === 'row' ? delta : 0, false, false);
    return;
  }
  const n = sel.ranges.length;
  const clip = (/** @type {Range} */ rg) => ({ r0: rg.r0, c0: rg.c0, r1: Math.min(rg.r1, L.nRows - 1), c1: Math.min(rg.c1, L.nCols - 1) });
  // The range holding the active cell (the latest one that does).
  let k = n - 1;
  while (k > 0 && !selectionContainsIn([sel.ranges[k]], sel.active)) k--;
  let rg = clip(sel.ranges[k]);
  let { r, c } = sel.active;
  for (let guard = 0; guard < 100000; guard++) {
    let wrapped = false;
    if (major === 'row') {
      c += delta;
      if (c > rg.c1) (c = rg.c0), (r += 1), (wrapped = r > rg.r1);
      else if (c < rg.c0) (c = rg.c1), (r -= 1), (wrapped = r < rg.r0);
    } else {
      r += delta;
      if (r > rg.r1) (r = rg.r0), (c += 1), (wrapped = c > rg.c1);
      else if (r < rg.r0) (r = rg.r1), (c -= 1), (wrapped = c < rg.c0);
    }
    if (wrapped) {
      // Past the end (start) of this range: the first (last) cell of the next (previous) range.
      k = (k + delta + n) % n;
      rg = clip(sel.ranges[k]);
      r = delta > 0 ? rg.r0 : rg.r1;
      c = delta > 0 ? rg.c0 : rg.c1;
    }
    if (rowHeight(L, r) === 0 || colWidth(L, c) === 0) continue;
    const m = masterOf(view, r, c);
    if (m.r !== r || m.c !== c) continue;
    break;
  }
  if (k === n - 1) view.sel = { ...sel, active: { r, c } };
  else {
    // The range holding the active cell becomes the last one (the one Shift+Arrow / Shift+click extend).
    const ranges = [...sel.ranges.slice(k + 1), ...sel.ranges.slice(0, k + 1)];
    const cur = ranges[n - 1];
    view.sel = { ranges, active: { r, c }, anchor: { r: cur.r0, c: cur.c0 }, cursor: { r: cur.r1, c: cur.c1 } };
  }
  selectionChanged(view, { r, c });
}

/**
 * Ctrl+. (Excel): the active cell moves clockwise to the next corner of its range (top-left, top-right, bottom-right,
 * bottom-left; from a cell that is no corner, to the top-left one), and the range is now extended from that corner, so
 * Shift+Arrow moves the opposite corner. The selection itself does not change.
 * @param {SheetView} view
 */
function nextCorner(view) {
  const sel = view.sel;
  const n = sel.ranges.length;
  // The range holding the active cell (the latest one that does).
  let k = n - 1;
  while (k > 0 && !selectionContainsIn([sel.ranges[k]], sel.active)) k--;
  const rg = sel.ranges[k];
  /** @type {Cell[]} */
  const corners = [
    { r: rg.r0, c: rg.c0 },
    { r: rg.r0, c: rg.c1 },
    { r: rg.r1, c: rg.c1 },
    { r: rg.r1, c: rg.c0 },
  ];
  // A merged active cell is at every corner it covers: the next stop is the first corner clockwise after them.
  const area = cellArea(view, sel.active.r, sel.active.c);
  const inArea = corners.map((p) => selectionContainsIn([area], p));
  if (inArea.every(Boolean)) return; // one cell or one merged area: no other corner
  const next = inArea.some(Boolean) ? [0, 1, 2, 3].find((j) => !inArea[j] && inArea[(j + 3) % 4]) ?? 0 : 0;
  const corner = corners[next];
  const opposite = corners[(next + 2) % 4];
  const active = masterOf(view, corner.r, corner.c);
  // The range holding the active cell becomes the last one (the one Shift+Arrow / Shift+click extend).
  const ranges = k === n - 1 ? sel.ranges : [...sel.ranges.slice(k + 1), ...sel.ranges.slice(0, k + 1)];
  setSelection(view, ranges, active, { anchor: corner, cursor: opposite });
}

/**
 * PageUp / PageDown (Alt: left / right) like Excel: scrolls by the rows (columns) that fit on the screen, so every
 * page starts with a whole row, and moves the active cell by the same number of rows. Up undoes down.
 * @param {SheetView} view @param {number} dir @param {boolean} extend @param {boolean} horizontal
 */
function pageMove(view, dir, extend, horizontal) {
  const g = /** @type {GridState} */ (G);
  const L = /** @type {Layout} */ (view.L);
  const from = extend ? view.sel.cursor : view.sel.active;
  const lines = horizontal ? L.colLeft : L.rowTop;
  const n = horizontal ? L.nCols : L.nRows;
  const frozen = horizontal ? L.fc : L.fr;
  const room = Math.max(1, horizontal ? g.viewW - L.B : g.viewH - L.A);
  const pos = lines[frozen] + (horizontal ? g.dom.scroller.scrollLeft : virtualScrollTop());
  // First line fully shown in the scrolling area.
  let top = findIndex(lines, n, pos);
  if (lines[top] < pos - 0.5) top = Math.min(n - 1, top + 1);
  // First line not fully shown below the window = one page further on.
  const pageEnd = Math.max(top + 1, findIndex(lines, n, lines[top] + room));
  let next;
  if (dir > 0) next = Math.min(n - 1, pageEnd);
  else {
    next = findIndex(lines, n, lines[top] - room);
    if (lines[next] < lines[top] - room - 0.5) next++;
    next = clamp(next, frozen, top);
  }
  // At the top (end) the window cannot move: the active cell still moves by a page.
  const delta = next !== top ? next - top : dir * (pageEnd - top);
  const at = clamp((horizontal ? from.c : from.r) + delta, 0, n - 1);
  const offset = lines[next] - lines[frozen];
  if (horizontal) setVirtualScroll(view, undefined, offset);
  else setVirtualScroll(view, offset, undefined);
  jumpTo(view, horizontal ? { r: from.r, c: visibleCol(L, at) } : { r: visibleRow(L, at), c: from.c }, extend);
}

/**
 * Ctrl+PageUp/PageDown: previous/next visible sheet. Returns false when there is none (a one-sheet file, CSV, or the
 * first / last sheet): the key is then left to VS Code, whose Ctrl+PageUp/PageDown goes to the previous/next editor.
 * @param {number} dir
 */
function switchSheet(dir) {
  if (!G) return false;
  const order = G.meta.sheets.filter((s) => s.state === 'visible' || G?.revealed.has(s.index)).map((s) => s.index);
  const pos = order.indexOf(G.sheet);
  const next = order[pos + dir];
  if (next === undefined) return false;
  activateSheet(next);
  return true;
}

/**
 * Ctrl+A / Ctrl+Shift+Space like Excel: the current region around the active cell first; the whole sheet when that
 * region is already selected or the active cell has no data around it. The active cell stays.
 * @param {SheetView} view
 */
function selectRegionOrAll(view) {
  // Pressed again right after it selected the region: the whole sheet, without searching again.
  if (G && lastRegion.sheet === G.sheet && lastRegion.version === G.selVersion) {
    selectAll(view);
    return;
  }
  searchThen(
    () => null,
    (alive) => currentRegion(view, alive),
    (rg) => {
      const sel = view.sel;
      const area = cellArea(view, sel.active.r, sel.active.c);
      if (sameRange(rg, area) || (sel.ranges.length === 1 && sameRange(sel.ranges[0], rg))) selectAll(view);
      else {
        setSelection(view, [rg], sel.active, { anchor: { r: rg.r0, c: rg.c0 }, cursor: { r: rg.r1, c: rg.c1 }, reveal: null });
        if (G) lastRegion = { sheet: view.index, version: G.selVersion };
      }
    },
  );
}

/** The selection Ctrl+A made last (sheet, G.selVersion right after it). */
let lastRegion = { sheet: -1, version: -1 };

/**
 * Excel's CurrentRegion of the active cell: grown while a row or column next to it (diagonals included) has a
 * non-empty cell, and over merged cells. Counting with the host skips whole blocks of rows / columns while the
 * region's cells there are all filled; otherwise columns are checked one count at a time and rows are read row by
 * row (one 256-row fetch per block), so big tables do not have to be loaded.
 * @param {SheetView} view
 * @param {() => void} alive  throws when the search is superseded (checked before every request)
 * @returns {Promise<Range>}
 */
async function currentRegion(view, alive) {
  const sheet = view.index;
  const lastR = view.meta.rowCount - 1;
  const lastC = view.meta.colCount - 1;
  const a = view.sel.active;
  let rg = cellArea(view, a.r, a.c);
  const count = (/** @type {Range} */ r) => {
    alive();
    return countCells(sheet, [r]);
  };
  /** Rows fetched for this search. @type {Map<number, RowData | null>} */
  const fetched = new Map();
  const rowHas = async (/** @type {number} */ r, /** @type {number} */ c0, /** @type {number} */ c1) => {
    if (r < 0 || r > lastR) return false;
    let row = getRow(sheet, r);
    if (row === undefined) {
      if (!fetched.has(r)) {
        const b0 = Math.floor(r / BLOCK_ROWS) * BLOCK_ROWS;
        const b1 = Math.min(lastR, b0 + BLOCK_ROWS - 1);
        alive();
        const rows = await fetchRows(sheet, b0, b1);
        for (let x = b0; x <= b1; x++) fetched.set(x, rows.get(x) ?? null);
      }
      row = fetched.get(r) ?? null;
    }
    if (!row) return false;
    for (let i = lowerBound(row.cells, Math.max(0, c0)); i < row.cells.length && row.cells[i].c <= c1; i++) if (isFilled(row.cells[i])) return true;
    return false;
  };
  const growRows = async (/** @type {number} */ dir) => {
    let grew = false;
    let jump = BLOCK_ROWS;
    for (;;) {
      const edge = dir > 0 ? rg.r1 : rg.r0;
      if (dir > 0 ? edge >= lastR : edge <= 0) return grew;
      const first = edge + dir;
      const far = dir > 0 ? Math.min(lastR, edge + jump) : Math.max(0, edge - jump);
      const lo = Math.min(first, far);
      const hi = Math.max(first, far);
      const width = rg.c1 - rg.c0 + 1;
      if (hi > lo && (await count({ r0: lo, r1: hi, c0: rg.c0, c1: rg.c1 })) === (hi - lo + 1) * width) {
        rg = dir > 0 ? { ...rg, r1: hi } : { ...rg, r0: lo };
        grew = true;
        jump = Math.min(jump * 2, Math.max(BLOCK_ROWS, Math.floor(PROBE_CELLS / width)));
        continue;
      }
      jump = BLOCK_ROWS;
      // Row by row to the end of this block of rows.
      const blockEnd = dir > 0 ? Math.min(lastR, (Math.floor(first / BLOCK_ROWS) + 1) * BLOCK_ROWS - 1) : Math.floor(first / BLOCK_ROWS) * BLOCK_ROWS;
      let r = first;
      while ((dir > 0 ? r <= blockEnd : r >= blockEnd) && (await rowHas(r, rg.c0 - 1, rg.c1 + 1))) r += dir;
      if (r !== first) {
        rg = dir > 0 ? { ...rg, r1: r - 1 } : { ...rg, r0: r + 1 };
        grew = true;
      }
      if (dir > 0 ? r <= blockEnd : r >= blockEnd) return grew; // stopped at an empty row
    }
  };
  const growCols = async (/** @type {number} */ dir) => {
    let grew = false;
    let jump = 8;
    for (;;) {
      const edge = dir > 0 ? rg.c1 : rg.c0;
      if (dir > 0 ? edge >= lastC : edge <= 0) return grew;
      const first = edge + dir;
      const far = dir > 0 ? Math.min(lastC, edge + jump) : Math.max(0, edge - jump);
      const lo = Math.min(first, far);
      const hi = Math.max(first, far);
      const height = rg.r1 - rg.r0 + 1;
      if (hi > lo && (await count({ r0: rg.r0, r1: rg.r1, c0: lo, c1: hi })) === (hi - lo + 1) * height) {
        rg = dir > 0 ? { ...rg, c1: hi } : { ...rg, c0: lo };
        grew = true;
        jump = Math.min(jump * 2, Math.max(1, Math.floor(PROBE_CELLS / height)));
        continue;
      }
      jump = 8;
      if (!(await count({ r0: Math.max(0, rg.r0 - 1), r1: Math.min(lastR, rg.r1 + 1), c0: first, c1: first }))) return grew;
      rg = dir > 0 ? { ...rg, c1: first } : { ...rg, c0: first };
      grew = true;
    }
  };
  for (let round = 0; round < 64; round++) {
    let grew = false;
    for (const dir of [-1, 1]) if (await growRows(dir)) grew = true;
    for (const dir of [-1, 1]) if (await growCols(dir)) grew = true;
    const snapped = snapRange(view, rg);
    if (!sameRange(snapped, rg)) {
      rg = snapped;
      grew = true;
    }
    if (!grew) break;
  }
  return rg;
}

// ----- CLIPBOARD -----
// Ctrl+C copies the selection as TSV (display text; fields with tab, newline or quote are quoted) plus a
// simple HTML table. Hidden rows and columns (hidden in the file or by a filter) are left out, as in the text and
// HTML Excel puts on the clipboard; a selection of hidden cells only keeps them. Text cells of a workbook are marked as
// text in the HTML (mso-number-format, as Excel marks them), so pasting into Excel keeps '007', '1-2' or '=1+1' as text
// instead of turning them into numbers, dates or formulas. A CSV file has no cell types: its fields are left to Excel's
// paste, which converts them as Excel does when it opens the file. One cell (or one merged area) is copied as its
// display text alone: plain text, never quoted, no table and no line break added. Rows that are not cached are fetched
// first, then copied the same way (or written as plain text with the async clipboard API when the browser refuses a
// copy event).

/**
 * 'cell' = one cell or one merged area (plain text only), 'single' = one range, 'rows' / 'cols' = several ranges
 * stacked vertically / side by side.
 * @typedef {'cell' | 'single' | 'rows' | 'cols'} CopyMode
 */

/** Text prepared for the next `copy` event (set by the keyboard handler); html '' = plain text only. @type {{ text: string, html: string, cells: number, values?: string[][] } | null} */
let pendingCopy = null;

/** The last copy from this grid: a paste whose plain text is still `text` pastes `values` (exact numbers, text stays text). @type {{ text: string, values: string[][] } | null} */
let lastCopy = null;

/** Remembers what was put on the clipboard. @param {{ text: string, values?: string[][] }} payload */
function rememberCopy(payload) {
  lastCopy = payload.values ? { text: payload.text, values: payload.values } : null;
}

/** Line endings and one final line break do not matter when the clipboard text is compared. @param {string} text */
function clipboardKey(text) {
  return text.replace(/\r\n?/g, '\n').replace(/\n$/, '');
}

/** The dashed border around the copied cells (null: takes it away). @param {{ view: SheetView, ranges: Range[] } | null} plan */
function markCopied(plan) {
  if (!G || (!plan && !G.copied)) return;
  G.copied = plan;
  G.selVersion++;
  scheduleRender();
}

function copySelectionFromKeyboard() {
  if (!G) return;
  const plan = planCopy(activeView());
  if (typeof plan === 'string') {
    setStatusMessage(plan, 'warn');
    return;
  }
  const payload = buildCopyPayload(plan.view, plan.ranges, plan.mode, (r) => getRow(plan.view.index, r));
  if (!payload) {
    copyAsync(plan);
    return;
  }
  copyPayload(payload);
  markCopied(plan);
}

/**
 * Puts a payload on the clipboard through a copy event (text + HTML), else (execCommand refused, or no copy event
 * reached onCopyEvent) as plain text with the async clipboard API.
 * @param {{ text: string, html: string, cells: number, values?: string[][] }} payload
 */
function copyPayload(payload) {
  rememberCopy(payload);
  pendingCopy = payload;
  let ok = false;
  try {
    ok = document.execCommand('copy');
  } catch {
    ok = false;
  }
  if (!ok || pendingCopy) {
    pendingCopy = null;
    writeClipboard(payload.text, payload.cells);
  }
}

/**
 * Native copy (VS Code's context menu or Edit menu, Cmd+C forwarded by VS Code) while the grid has the focus, or
 * while the focus is lost on <body> after the grid or the cell text box had it: VS Code's context menu takes the
 * focus away before its Copy runs (see wireGridEvents). The box then gives its selected text.
 * @param {ClipboardEvent} e
 */
function onCopyEvent(e) {
  if (!G || !e.clipboardData) return;
  const focus = document.activeElement;
  const lost = !focus || focus === document.body ? G.lostFocus : null;
  const box = G.cellBox;
  if (box && lost === box.el) {
    const text = box.el.value.slice(box.el.selectionStart, box.el.selectionEnd);
    if (text) {
      e.preventDefault();
      e.clipboardData.setData('text/plain', text);
    }
    return;
  }
  if (focus !== G.dom.scroller && lost !== G.dom.scroller) return;
  let payload = pendingCopy;
  pendingCopy = null;
  if (!payload) {
    const plan = planCopy(activeView());
    if (typeof plan === 'string') {
      e.preventDefault();
      setStatusMessage(plan, 'warn');
      return;
    }
    payload = buildCopyPayload(plan.view, plan.ranges, plan.mode, (r) => getRow(plan.view.index, r));
    if (!payload) {
      e.preventDefault();
      copyAsync(plan);
      return;
    }
    markCopied(plan);
  }
  e.preventDefault();
  rememberCopy(payload);
  e.clipboardData.setData('text/plain', payload.text);
  if (payload.html) e.clipboardData.setData('text/html', payload.html);
  setStatusMessage(payload.cells ? `Copied ${formatCount(payload.cells)} cell${payload.cells === 1 ? '' : 's'}` : 'Copied', 'info');
}

/**
 * Validates the selection for copying (Excel rules for multiple ranges).
 * @param {SheetView} view
 * @returns {{ view: SheetView, ranges: Range[], mode: CopyMode, cells: number } | string}
 */
function planCopy(view) {
  const sm = view.meta;
  const sel = view.sel;
  const area = cellArea(view, sel.active.r, sel.active.c);
  if (sel.ranges.length === 1 && sameRange(sel.ranges[0], area)) return { view, ranges: [area], mode: 'cell', cells: 1 };
  const ranges = view.sel.ranges.map((rg) => ({
    r0: rg.r0,
    c0: rg.c0,
    r1: isFullCols(view, rg) ? Math.max(rg.r0, sm.rowCount - 1) : rg.r1,
    c1: isFullRows(view, rg) ? Math.max(rg.c0, sm.colCount - 1) : rg.c1,
  }));
  /** @type {CopyMode} */
  let mode = 'single';
  if (ranges.length > 1) {
    const sameRows = ranges.every((rg) => rg.r0 === ranges[0].r0 && rg.r1 === ranges[0].r1);
    const sameCols = ranges.every((rg) => rg.c0 === ranges[0].c0 && rg.c1 === ranges[0].c1);
    if (sameRows) {
      mode = 'cols';
      ranges.sort((a, b) => a.c0 - b.c0);
    } else if (sameCols) {
      mode = 'rows';
      ranges.sort((a, b) => a.r0 - b.r0);
    } else return "This action won't work on multiple selections.";
  }
  let cells = 0;
  for (const rg of ranges) cells += (rg.r1 - rg.r0 + 1) * (rg.c1 - rg.c0 + 1);
  if (cells > COPY_CELL_LIMIT) return `The selection is too large to copy (${formatCount(cells)} cells; the limit is ${formatCount(COPY_CELL_LIMIT)}).`;
  return { view, ranges, mode, cells };
}

/**
 * Builds TSV + HTML for the ranges (mode 'cell': the cell's display text, html ''); null when a needed row is not
 * available.
 * @param {SheetView} view @param {Range[]} ranges @param {CopyMode} mode
 * @param {(r: number) => RowData | null | undefined} rowOf
 * `values`: per copied cell, the text that pastes the same value back inside FileStudio (exact number, apostrophe for
 * text that would read as a value); used on paste while the clipboard still holds `text`.
 * @returns {{ text: string, html: string, cells: number, values: string[][] } | null}
 */
function buildCopyPayload(view, ranges, mode, rowOf) {
  if (mode === 'cell') {
    const { r0, c0 } = ranges[0];
    const over = getCellOverlay(view.index, r0, c0);
    if (over !== undefined) return { text: over, html: '', cells: 1, values: [[over]] };
    const row = rowOf(r0);
    if (row === undefined) return null;
    const cell = row ? findCell(row.cells, c0) : null;
    const text = displayText(cell);
    return { text, html: '', cells: 1, values: [[pasteTextOf(cell, text)]] };
  }
  const sm = view.meta;
  /** Rows (columns) of [a, b] that are not hidden; all of them when every one is hidden. */
  const shown = (/** @type {number} */ a, /** @type {number} */ b, /** @type {Record<number, { hidden?: boolean }>} */ info) => {
    /** @type {number[]} */
    const out = [];
    for (let i = a; i <= b; i++) if (info[i]?.hidden !== true) out.push(i);
    if (out.length) return out;
    for (let i = a; i <= b; i++) out.push(i);
    return out;
  };
  /** @type {string[][]} */
  const table = [];
  /** Per table cell: a text cell (marked as text in the HTML). @type {boolean[][]} */
  const isText = [];
  /** @type {string[][]} */
  const values = [];
  const markText = G?.kind === 'sheet';
  /** @param {number} r @param {number[]} cols ascending @param {string[]} out @param {boolean[]} outText @param {string[]} outVal */
  const appendRow = (r, cols, out, outText, outVal) => {
    const row = rowOf(r);
    if (row === undefined) return false;
    const cells = row ? row.cells : NO_CELLS;
    let i = cols.length ? lowerBound(cells, cols[0]) : 0;
    for (const c of cols) {
      while (i < cells.length && cells[i].c < c) i++;
      let text = '';
      let str = false;
      let val = '';
      const over = getCellOverlay(view.index, r, c);
      if (over !== undefined) {
        text = val = over; // what the grid shows; whether it is text is known when the host's rows arrive
      } else if (i < cells.length && cells[i].c === c) {
        const cell = cells[i++];
        const covered = view.mergeIndex.size && mergeAt(view, r, c) >= 0 && !(masterOf(view, r, c).r === r && masterOf(view, r, c).c === c);
        if (!covered) {
          text = displayText(cell);
          str = markText && cell.t === 's' && text !== '';
          val = pasteTextOf(cell, text);
        }
      }
      out.push(text);
      outText.push(str);
      outVal.push(val);
    }
    return true;
  };
  if (mode === 'cols') {
    const { r0, r1 } = ranges[0];
    const colsOf = ranges.map((rg) => shown(rg.c0, rg.c1, sm.cols));
    for (const r of shown(r0, r1, sm.rows)) {
      /** @type {string[]} */
      const out = [];
      /** @type {boolean[]} */
      const outText = [];
      /** @type {string[]} */
      const outVal = [];
      for (const cols of colsOf) if (!appendRow(r, cols, out, outText, outVal)) return null;
      table.push(out);
      isText.push(outText);
      values.push(outVal);
    }
  } else {
    for (const rg of ranges) {
      const cols = shown(rg.c0, rg.c1, sm.cols);
      for (const r of shown(rg.r0, rg.r1, sm.rows)) {
        /** @type {string[]} */
        const out = [];
        /** @type {boolean[]} */
        const outText = [];
        /** @type {string[]} */
        const outVal = [];
        if (!appendRow(r, cols, out, outText, outVal)) return null;
        table.push(out);
        isText.push(outText);
        values.push(outVal);
      }
    }
  }
  const quote = (/** @type {string} */ s) => (/[\t\r\n"]/.test(s) ? `"${s.replace(/"/g, '""')}"` : s);
  const text = table.map((row) => row.map(quote).join('\t')).join('\r\n');
  const td = (/** @type {string} */ s, /** @type {boolean} */ str) => `<td${str ? ` style="mso-number-format:'\\@'"` : ''}>${escapeHtml(s).replace(/\r?\n/g, '<br>')}</td>`;
  const html = '<meta charset="utf-8"><table>' + table.map((row, i) => '<tr>' + row.map((s, j) => td(s, isText[i][j])).join('') + '</tr>').join('') + '</table>';
  return { text, html, cells: table.length * (table[0]?.length ?? 0), values };
}

/**
 * xlsx: the text that pastes this cell's value back exactly (Excel keeps the value on a copy inside the app): the full
 * number when the display text rounds it (1234.5678 shown as $1,234.57, 5 shown as "5.00 kg"), an apostrophe on text that
 * would read as a value ('007, '=1+1, 'true). Formulas and everything else: the display text.
 * @param {CellData | null | undefined} cell @param {string} text the display text
 */
function pasteTextOf(cell, text) {
  if (!cell || cell.f || G?.kind !== 'sheet') return text;
  if (cell.t === 's') return textReadsAsValue(text) ? `'${text}` : text;
  if (cell.t === 'n' && typeof cell.v === 'number' && Number.isFinite(cell.v)) return exactNumberText(text, cell.v, true) ?? text;
  return text;
}

/**
 * The text to paste for number v shown as `text`, or null when the text already reads back as v. A plain number shape
 * keeps its % or $ (so a General target still gets that format); any other display text ("5.00 kg", " 1/2") gives the
 * bare number when `anyShape`, else null.
 * @param {string} text @param {number} v @param {boolean} anyShape
 * @returns {string | null}
 */
function exactNumberText(text, v, anyShape) {
  const shape = numberShape(text);
  if (!shape) return anyShape ? formulaBarNumber(v) : null;
  if (shape.n === v || Math.abs(shape.n - v) <= Math.abs(v) * 1e-15) return null;
  if (shape.percent) return `${formulaBarNumber(v * 100)}%`;
  return (shape.currency ? '$' : '') + formulaBarNumber(v);
}

/**
 * A display text in a plain number shape ($, thousands separators, spaces, a trailing %, negative parentheses) and the
 * number it reads as; null for anything else (dates, units, fractions).
 * @param {string} text
 * @returns {{ n: number, percent: boolean, currency: boolean } | null}
 */
function numberShape(text) {
  let t = text.trim();
  const percent = t.endsWith('%');
  if (percent) t = t.slice(0, -1);
  let neg = false;
  if (/^\(.*\)$/.test(t)) {
    neg = true;
    t = t.slice(1, -1);
  }
  const currency = t.includes('$');
  t = t.replace(/[$,\s]/g, '');
  if (!/^[-+]?(?:\d+\.?\d*|\.\d+)(?:[eE][-+]?\d+)?$/.test(t)) return null;
  let n = Number(t) / (percent ? 100 : 1);
  if (neg) n = -n;
  return { n, percent, currency };
}

/**
 * Fetches the rows of a large selection, then writes the clipboard asynchronously.
 * @param {{ view: SheetView, ranges: Range[], mode: CopyMode, cells: number }} plan
 */
async function copyAsync(plan) {
  if (!G) return;
  const grid = G;
  setStatusMessage('Copying…', 'info', 0);
  try {
    let r0 = Infinity;
    let r1 = -1;
    let c0 = Infinity;
    let c1 = -1;
    for (const rg of plan.ranges) {
      r0 = Math.min(r0, rg.r0);
      r1 = Math.max(r1, rg.r1);
      c0 = Math.min(c0, rg.c0);
      c1 = Math.max(c1, rg.c1);
    }
    // Only the copied columns are fetched (merged-cell coverage comes from the sheet meta, not from the rows).
    const rows = await fetchRows(plan.view.index, r0, r1, { c0, c1 });
    if (G !== grid) return;
    const payload = buildCopyPayload(plan.view, plan.ranges, plan.mode, (r) => rows.get(r) ?? null);
    if (!payload) return;
    copyPayload(payload);
    markCopied(plan);
  } catch (err) {
    setStatusMessage(`Copy failed: ${err instanceof Error ? err.message : String(err)}`, 'warn');
  }
}

/** @param {string} text @param {number} cells */
async function writeClipboard(text, cells) {
  try {
    await navigator.clipboard.writeText(text);
    setStatusMessage(`Copied ${formatCount(cells)} cell${cells === 1 ? '' : 's'}`, 'info');
  } catch (err) {
    setStatusMessage('Copy failed: the clipboard is not available.', 'warn');
    logError('Clipboard write failed', err);
  }
}

// ----- CELL TEXT BOX -----
// (v0.2.0) The box is also the cell EDITOR while the host allows editing (editState.editable and the kind setCells): F2,
// a double-click or typing open it, Enter / Tab / Shift+ commit and move, Esc cancels, Alt+Enter is a line break. Every way
// it can close is one call of closeCellBox(reason) with a fixed rule per reason (CELLBOX_RULES). The rest of this comment
// describes the read-only box of 0.1.2, which is what the box is while the grid is read-only.
// Double-clicking a cell opens Excel's in-cell edit box, read-only: a textarea that refuses every edit, over the cell
// (or merged area), with the cell's display text, all of it selected. Part of it can be selected with the mouse or keyboard and
// copied: the textarea's own copy (plain text); the grid's copy handler only acts while the grid has the focus.
// Nothing can be typed, pasted, cut or dropped, and nothing is sent to the host. It lies outside the scroller, so a
// mirrored right-to-left sheet does not mirror its text, and rotated text is shown unrotated. It closes on Escape,
// Enter or Tab, a click elsewhere, scrolling, a sheet switch, zoom, invalidate, a theme change or a resize; the focus
// then goes back to the grid, whose selection is unchanged. (A double-click on a header border, Excel's autofit, is
// phase 3: headers ignore double-clicks.)

/**
 * @typedef {object} CellBox
 * @property {HTMLTextAreaElement} el
 * @property {number} sheet
 * @property {number} r          top-left cell of the cell / merged area
 * @property {number} c
 * @property {number} st         scroller position when it opened: a scroll event at that position keeps it open
 * @property {number} sl
 * @property {boolean} loaded    the cell's row was loaded (else onRows fills the text in when it arrives)
 * @property {boolean} menu      a context menu was opened on it and the focus has not come back since: VS Code's menu
 *   takes the focus away (to <body>), which must not close the box (its Copy copies the box's selected text)
 * @property {'view' | 'edit' | 'replace'} mode  view = the read-only box of 0.1.2; edit = F2 / double-click / formula bar; replace = typing
 * @property {string} initialValue  an editor: the text the edit started from (what "unchanged" means)
 * @property {boolean} [draftSent]  an editor: the host was told (once) that the text was typed in (B5)
 * @property {boolean} composing    an IME composition is running (it never commits)
 * @property {boolean} [drawn]      (0.2.2) an editor: it belongs to the cell the user saw (F2, a click), not to the position; see own moves
 * @property {boolean} [held]       (0.2.2) the grid is rebuilt under it (holdCellBox): nothing closes it
 */

/** @param {MouseEvent} e */
function onGridDblClick(e) {
  e.preventDefault();
  if (!G || e.button !== 0 || e.ctrlKey || e.metaKey || e.shiftKey || e.altKey) return;
  const sc = G.dom.scroller;
  const rect = sc.getBoundingClientRect();
  const vx = scrollerX(rect, e.clientX);
  const vy = e.clientY - rect.top;
  if (vx >= sc.clientWidth || vy >= sc.clientHeight || vx < 0 || vy < 0) return; // scrollbars
  const hit = hitTest(vx, vy);
  if (hit.area !== 'cell') return;
  const view = activeView();
  const m = masterOf(view, hit.r, hit.c);
  openCellBox(view, m.r, m.c, { mode: 'edit', caretAtEnd: isCellEditable() });
}

/**
 * What opens the in-cell box and how.
 * @typedef {object} CellBoxOpen
 * @property {'view' | 'edit' | 'replace'} [mode]  'edit' (F2, double-click, formula bar) and 'replace' (typing) only while the
 *   grid is editable; otherwise, and by default, the read-only box of 0.1.2
 * @property {boolean} [caretAtEnd]  caret at the end of the text; else all of it selected
 * @property {string} [text]         'replace': what the user typed to start the edit
 * @property {boolean} [focus]       false: the formula bar keeps the focus (it is the second editor of the same cell)
 */

/**
 * Opens (or re-opens) the in-cell box of a cell. Read-only mode: all of the display text selected (double-click) or the
 * caret at its end (F2), nothing can be changed. Edit modes (grid editable): the text starts as the cell's edit text
 * (editStartText); 'replace' starts with what the user typed. Opening a box first ends an editor that is still open
 * (commit, like clicking elsewhere).
 * @param {SheetView} view @param {number} r @param {number} c  top-left cell of the cell / merged area
 * @param {CellBoxOpen} [opts]
 */
function openCellBox(view, r, c, opts = {}) {
  const g = /** @type {GridState} */ (G);
  closeCellBox('blur', false);
  const host = g.dom.scroller.parentElement;
  if (!view.L || !host) return;
  hoverReset();
  closeMenu();
  scrollCellIntoView(view, r, c);
  const cell = cellAt(view, r, c);
  /** @type {'view' | 'edit' | 'replace'} */
  const mode = isCellEditable() ? opts.mode || 'view' : 'view';
  const original = mode === 'view' ? '' : editStartText(view, r, c, cell);
  const text = mode === 'view' ? (cell ? displayText(cell) : '') : mode === 'replace' ? opts.text || '' : original;
  const caretAtEnd = opts.caretAtEnd === true || mode === 'replace';
  const el = mode === 'view' ? buildViewCellBox(r, c, text) : buildEditCellBox(r, c);
  el.value = text;
  const sc = g.dom.scroller;
  g.cellBox = { el, sheet: view.index, r, c, st: sc.scrollTop, sl: sc.scrollLeft, loaded: cell !== undefined, menu: false, mode, initialValue: original, composing: false, drawn: mode === 'edit' || drawnPoint };
  host.appendChild(el);
  layoutCellBox(view, el, r, c, cell);
  if (opts.focus !== false) {
    el.focus({ preventScroll: true });
    el.setSelectionRange(caretAtEnd ? el.value.length : 0, el.value.length);
    el.scrollTop = caretAtEnd ? el.scrollHeight : 0;
  }
  if (mode !== 'view') {
    syncFormulaFromBox();
    noteDraftTyped();
  }
}

/**
 * The read-only box (0.1.2). Not the readonly attribute: Chrome then ignores the keys that move the caret (Shift+Arrow,
 * Home, End), so the text could not be selected from the keyboard. Every edit is cancelled instead (beforeinput, paste,
 * cut, drop); an IME composition, which cannot be cancelled, is undone by the input handler.
 * @param {number} r @param {number} c @param {string} text
 * @returns {HTMLTextAreaElement}
 */
function buildViewCellBox(r, c, text) {
  /** @type {HTMLTextAreaElement} */
  const el = /** @type {HTMLTextAreaElement} */ (
    h('textarea', {
      class: 'fv-cellbox',
      'aria-readonly': 'true',
      spellcheck: 'false',
      autocomplete: 'off',
      'aria-label': `${colName(c)}${r + 1} cell text, read-only`,
      onkeydown: (/** @type {KeyboardEvent} */ e) => {
        if (G?.cellBox?.el === el) G.cellBox.menu = false;
        if (e.isComposing || (e.key !== 'Escape' && e.key !== 'Enter' && e.key !== 'Tab')) return;
        e.preventDefault();
        e.stopPropagation();
        closeCellBox('escape');
      },
      // Focus moving elsewhere in the view (F6, Ctrl+G, a click on the name box) closes it; switching to another
      // window keeps it, and the browser gives it the focus back. So does VS Code's context menu on it.
      onblur: () => {
        if (G?.cellBox?.el === el && document.hasFocus() && !G.cellBox.menu) closeCellBox('blur', false);
      },
      oncontextmenu: () => {
        if (G?.cellBox?.el === el) G.cellBox.menu = true;
      },
      onwheel: (/** @type {WheelEvent} */ e) => onCellBoxWheel(e, el),
      onbeforeinput: (/** @type {Event} */ e) => e.preventDefault(),
      oninput: () => {
        if (el.value === text) return;
        const at = Math.min(el.selectionStart, text.length);
        el.value = text;
        el.setSelectionRange(at, at);
      },
      onpaste: (/** @type {Event} */ e) => e.preventDefault(),
      oncut: (/** @type {Event} */ e) => e.preventDefault(),
      ondrop: (/** @type {Event} */ e) => e.preventDefault(),
      ondragstart: (/** @type {Event} */ e) => e.preventDefault(),
    })
  );
  return el;
}

/**
 * The editor box. Its text is the one source of truth of an edit: the formula bar mirrors it (and the other way round).
 * @param {number} r @param {number} c
 * @returns {HTMLTextAreaElement}
 */
function buildEditCellBox(r, c) {
  /** @type {HTMLTextAreaElement} */
  const el = /** @type {HTMLTextAreaElement} */ (
    h('textarea', {
      class: 'fv-cellbox',
      'aria-readonly': 'false',
      spellcheck: 'false',
      autocomplete: 'off',
      'aria-label': `${colName(c)}${r + 1} cell text`,
      onkeydown: (/** @type {KeyboardEvent} */ e) => onCellBoxKeyDown(e, el),
      onblur: (/** @type {FocusEvent} */ e) => onCellBoxBlur(e, el),
      oncontextmenu: () => {
        if (G?.cellBox?.el === el) G.cellBox.menu = true;
      },
      onwheel: (/** @type {WheelEvent} */ e) => onCellBoxWheel(e, el),
      oninput: () => onCellBoxInput(el),
      // An IME composition never commits: its Enter / Tab belong to the IME, and only compositionend ends it.
      oncompositionstart: () => {
        if (G?.cellBox?.el === el) G.cellBox.composing = true;
      },
      oncompositionend: () => {
        if (G?.cellBox?.el === el) G.cellBox.composing = false;
        onCellBoxInput(el);
      },
    })
  );
  return el;
}

/**
 * Keys of the editor box (contract §10, D-026). Ctrl+Z / Ctrl+Y / Ctrl+Shift+Z: the browser undoes the typing (no
 * preventDefault) and the key must not reach VS Code, which would undo the document. Ctrl+S commits and saves.
 * @param {KeyboardEvent} e @param {HTMLTextAreaElement} el
 */
function onCellBoxKeyDown(e, el) {
  const box = G?.cellBox;
  if (!G || !box || box.el !== el) return;
  box.menu = false;
  if (e.isComposing || box.composing || e.keyCode === 229) return;
  const ctrl = e.ctrlKey || e.metaKey;
  const key = e.key.toLowerCase();
  if (ctrl && !e.altKey && (key === 'z' || key === 'y')) {
    e.stopPropagation();
    return;
  }
  if (ctrl && !e.altKey && !e.shiftKey && key === 's') {
    e.preventDefault();
    e.stopPropagation();
    endCellEdit('save', 0, 'save');
    return;
  }
  if (e.altKey && !ctrl && e.key === 'Enter') {
    e.preventDefault();
    e.stopPropagation();
    insertLineBreak(el);
    return;
  }
  if (ctrl && !e.altKey && !e.shiftKey && e.key === 'Enter') {
    // Excel: Ctrl+Enter commits and stays in the cell.
    e.preventDefault();
    e.stopPropagation();
    endCellEdit('enter', 0);
    return;
  }
  if (ctrl || e.altKey) return;
  if (e.key === 'Enter' || e.key === 'Tab') {
    e.preventDefault();
    e.stopPropagation();
    endCellEdit(e.key === 'Enter' ? 'enter' : 'tab', e.shiftKey ? -1 : 1);
  } else if (e.key === 'Escape') {
    e.preventDefault();
    e.stopPropagation();
    cancelCellEdit();
  }
}

/**
 * The editor lost the focus: that commits, unless the window itself lost it (VS Code's menus, another window: the
 * browser gives it back), a context menu is open on it, or the focus went to the formula bar (the same edit).
 * @param {FocusEvent} e @param {HTMLTextAreaElement} el
 */
function onCellBoxBlur(e, el) {
  const box = G?.cellBox;
  if (!G || !box || box.el !== el || !document.hasFocus() || box.menu) return;
  if (e.relatedTarget === G.dom.formula) return;
  closeCellBox('blur', false);
}

/** @param {HTMLTextAreaElement} el */
function onCellBoxInput(el) {
  if (G?.cellBox?.el !== el) return;
  noteDraftTyped();
  syncFormulaFromBox();
  relayoutCellBox();
}

/**
 * 0.2.1 B5: tells the host once per editor that the text differs from where it started, so the tab is marked unsaved and
 * closing it with the mouse asks first. It changes nothing in the file (the host only marks the tab).
 */
function noteDraftTyped() {
  const box = G?.cellBox;
  if (!G || G.kind !== 'sheet' || !box || box.mode === 'view' || box.draftSent || box.el.value === box.initialValue) return;
  box.draftSent = true;
  post({ type: 'draftTyped' });
}

/**
 * 0.2.1 B5: the host is saving (the close prompt's Save, Save All, auto save): an open editor with typed text commits it
 * first, then the host is told (after the edit message). An editor the user is typing in right now (focus inside it) is
 * left alone: auto save after a delay must not cut the typing. Ctrl+S inside the editor already commits it itself.
 * @param {number} id
 */
function sheetOnFlushRequest(id) {
  const box = G?.cellBox;
  const typing = !!box && document.hasFocus() && document.activeElement === box.el;
  if (box && box.mode !== 'view' && !typing && box.el.value !== box.initialValue) closeCellBox('blur', false);
  // A save may make the tab clean while the editor stays open: more typing must tell the host again (B5).
  if (box && typing) box.draftSent = false;
  if (tabRename) {
    if (document.hasFocus() && document.activeElement === tabRename.input) tabRename.draftSent = false;
    else finishTabRename(true);
  }
  // The committed edit may wait behind an edit in flight: the host is told once every edit has been sent and answered.
  const started = Date.now();
  const answer = () => {
    const g = G;
    if (g && (g.inFlightEdit || g.sendQueue.length > 0) && Date.now() - started < 1500) setTimeout(answer, 20);
    else post({ type: 'flushed', id });
  };
  answer();
}

/** Alt+Enter: a line break at the caret (Excel). @param {HTMLTextAreaElement} el */
function insertLineBreak(el) {
  const start = el.selectionStart;
  el.setRangeText('\n', start, el.selectionEnd, 'end');
  onCellBoxInput(el);
}

/**
 * What closeCellBox does with an open EDITOR for each reason (contract §10): commit = send the text, cancel = drop it,
 * keep = leave it open (it is only moved). The read-only box of 0.1.2 closes for every reason.
 * @type {Record<string, 'commit' | 'cancel' | 'keep'>}
 */
const CELLBOX_RULES = {
  blur: 'commit',
  enter: 'commit',
  tab: 'commit',
  save: 'commit',
  sheetSwitch: 'commit',
  hidden: 'commit',
  escape: 'cancel',
  invalidate: 'cancel',
  notEditable: 'cancel',
  close: 'cancel',
  scroll: 'keep',
  zoom: 'keep',
  theme: 'keep',
  resize: 'keep',
};

/**
 * Closes the cell box, or ends the cell editor, by one fixed rule per reason (CELLBOX_RULES). With `focusGrid` the grid
 * takes the focus back when the box had it (or the focus was lost). `then: 'save'` asks the host to save after the edit.
 * @param {string} [reason] @param {boolean} [focusGrid] @param {'save'} [then]
 */
function closeCellBox(reason = 'close', focusGrid = true, then) {
  const box = G?.cellBox;
  if (!G || !box || box.held) return;
  const rule = box.mode === 'view' ? 'cancel' : CELLBOX_RULES[reason] || 'cancel';
  if (rule === 'keep') {
    relayoutSoon(); // moved in the next frame (a zoom or theme change is applied right after this call)
    return;
  }
  const text = box.el.value;
  // Cleared first: removing the focused box fires its blur handler, which must find it closed.
  G.cellBox = null;
  const hadFocus = document.activeElement === box.el;
  box.el.remove();
  if (focusGrid && (hadFocus || document.activeElement === document.body) && G.dom.scroller.isConnected) G.dom.scroller.focus({ preventScroll: true });
  if (box.mode === 'view') return;
  if (rule === 'commit') {
    const id = nextEditId;
    submitCellText(box.sheet, box.r, box.c, text, box.initialValue ?? '', then);
    if (box.drawn && nextEditId !== id && movePending()) drawnEdits.add(id);
  }
  updateFormulaBar();
}

/**
 * Enter / Tab / Ctrl+S in an editor: commit, give the grid the focus and move on (Enter down, Tab right, Shift back;
 * inside a selection of several cells the active cell walks through it, like in the grid).
 * @param {'enter' | 'tab' | 'save'} reason @param {number} delta @param {'save'} [then]
 */
function endCellEdit(reason, delta, then) {
  const box = G?.cellBox;
  if (!G || !box) return;
  const sheet = box.sheet;
  closeCellBox(reason, false, then);
  G.dom.scroller.focus({ preventScroll: true });
  const view = G.views.get(sheet);
  if (view && delta && sheet === G.sheet) cycleInSelection(view, reason === 'enter' ? 'col' : 'row', delta);
}

/** Esc in an editor (cell or formula bar): the edit is dropped, the grid has the focus. */
function cancelCellEdit() {
  if (!G) return;
  closeCellBox('escape', false);
  G.dom.scroller.focus({ preventScroll: true });
  updateFormulaBar();
}

let relayoutQueued = false;

/** relayoutCellBox in the next animation frame, once for any number of requests (a scroll fires many events). */
function relayoutSoon() {
  if (relayoutQueued) return;
  relayoutQueued = true;
  requestAnimationFrame(() => {
    relayoutQueued = false;
    relayoutCellBox();
  });
}

/** Moves the open box to its cell again (scroll, zoom, theme, resize, typing, patches). */
function relayoutCellBox() {
  const box = G?.cellBox;
  if (!G || !box) return;
  const view = G.views.get(box.sheet);
  if (!view || !view.L || G.sheet !== box.sheet) return;
  layoutCellBox(view, box.el, box.r, box.c, cellAt(view, box.r, box.c));
}

/**
 * Places the box over the cell in the cell's font, colours and alignment, grown to fit the text like Excel's edit box:
 * wider in the direction the text runs (to the right for left-aligned text, to the left for right-aligned, both ways
 * for centred; a wrapped cell keeps its width), taller for more lines, and never past the visible grid area (there
 * the text wraps and the box scrolls).
 * @param {SheetView} view @param {HTMLTextAreaElement} el @param {number} r @param {number} c
 * @param {CellData | null | undefined} cell
 */
function layoutCellBox(view, el, r, c, cell) {
  const g = /** @type {GridState} */ (G);
  const text = el.value;
  const L = /** @type {Layout} */ (view.L);
  const sc = g.dom.scroller;
  const host = /** @type {HTMLElement} */ (sc.parentElement);
  const s = cell ? cell.s || 0 : rowStyleIndex(view.meta, r) || L.colStyle[c] || 0;
  const S = styleInfo(s);
  const st = g.styles[s] || {};
  const fmtColor = cell && cell.t !== 'z' && !(cell.rt && cell.rt.length) ? numFmtColor(st.numFmt, cell) : undefined;
  const color = cellFontColor(fmtColor ?? st.font?.color, S.hasFill);
  // Alignment of the unrotated text (justify / distributed / fill read from the left).
  const hText = cellAlign(S.rot ? { ...S, rot: 0 } : S, cell ?? null);
  const align = hText === 'center' || hText === 'right' ? hText : 'left';

  // Scroller layout coordinates (before right-to-left mirroring) of the cell and of the visible area of its pane.
  const area = cellArea(view, r, c);
  const cEnd = Math.min(area.c1, L.nCols - 1);
  const rEnd = Math.min(area.r1, L.nRows - 1);
  const dx = area.c0 >= L.fc ? sc.scrollLeft : 0;
  const dy = area.r0 >= L.fr ? virtualScrollTop() : 0;
  const minX = area.c0 >= L.fc ? L.B : L.hdrW;
  const minY = area.r0 >= L.fr ? L.A : L.hdrH;
  const maxX = Math.max(minX, sc.clientWidth);
  const maxY = Math.max(minY, sc.clientHeight);
  const x0 = clamp(L.hdrW + L.colLeft[area.c0] - dx, minX, maxX);
  const x1 = clamp(L.hdrW + L.colLeft[cEnd + 1] - dx, x0, maxX);
  const y0 = clamp(L.hdrH + L.rowTop[area.r0] - dy, minY, maxY);
  const y1 = clamp(L.hdrH + L.rowTop[rEnd + 1] - dy, y0, maxY);
  // Host-relative screen coordinates.
  const rect = sc.getBoundingClientRect();
  const hr = host.getBoundingClientRect();
  const rtl = L.rtl;
  const vis = (/** @type {number} */ x) => (rtl ? rect.right - hr.left - x : rect.left - hr.left + x);
  const cellL = Math.min(vis(x0), vis(x1));
  const cellR = Math.max(vis(x0), vis(x1));
  const areaL = Math.min(vis(minX), vis(maxX));
  const areaR = Math.max(vis(minX), vis(maxX));
  const cellTop = rect.top - hr.top + y0;
  const areaT = rect.top - hr.top + minY;
  const areaB = rect.top - hr.top + maxY;
  const cellW = cellR - cellL;

  // 2px padding on each side (the accent frame is an outline outside the box); the widest line is measured like the
  // grid measures text (canvas), plus 2px for rounding.
  const frame = 4;
  // At least room for two characters (narrow columns).
  let width = Math.max(cellW, frame + Math.ceil(S.fontPx * 2));
  if (!S.wrap && text) {
    let widest = 0;
    for (const line of text.split('\n')) widest = Math.max(widest, measureText(S.font, line));
    const room = align === 'left' ? areaR - cellL : align === 'right' ? cellR - areaL : areaR - areaL;
    width = Math.min(Math.max(width, Math.ceil(widest) + frame + 2), Math.max(width, room));
  }
  const left = align === 'left' ? cellL : align === 'right' ? cellR - width : clamp((cellL + cellR - width) / 2, areaL, Math.max(areaL, areaR - width));
  const f = st.font || {};
  // Measured without a scrollbar (it would narrow the text while the height is 0).
  el.style.cssText =
    `left:${left}px;top:${cellTop}px;width:${width}px;height:0;overflow:hidden;` +
    `font:${S.italic ? 'italic ' : ''}${S.bold ? '700 ' : ''}${S.fontPx}px ${S.family};line-height:1.2;text-align:${align};` +
    (color ? `color:${color};` : '') +
    (S.bg ? `background-color:${S.bg};` : '') +
    textDecorationCss(f);
  // Taller for more lines (one layout read): down from the cell, moved up when there is no room below, never past the
  // visible grid (then the box scrolls).
  const want = Math.max(el.scrollHeight, y1 - y0, Math.ceil(S.fontPx * 1.2));
  const top = cellTop + want > areaB ? Math.max(areaT, areaB - want) : cellTop;
  el.style.top = `${top}px`;
  el.style.height = `${Math.max(y1 - y0, Math.min(want, areaB - top))}px`;
  el.style.overflow = '';
}

/**
 * Wheel over the cell text box: Ctrl zooms like over the grid; a wheel the box cannot use for its own text scrolls
 * the grid (which closes the box).
 * @param {WheelEvent} e @param {HTMLTextAreaElement} el
 */
function onCellBoxWheel(e, el) {
  if (!G) return;
  if (e.ctrlKey) {
    onGridWheel(e);
    return;
  }
  const down = e.deltaY > 0;
  const own = e.deltaY !== 0 && (down ? el.scrollTop + el.clientHeight < el.scrollHeight - 1 : el.scrollTop > 0);
  if (own) return;
  e.preventDefault();
  const sc = G.dom.scroller;
  const unit = e.deltaMode === 1 ? 16 : e.deltaMode === 2 ? G.viewH : 1;
  closeCellBox('scroll');
  sc.scrollTop += e.deltaY * unit;
  sc.scrollLeft += (isRtl() ? -1 : 1) * e.deltaX * unit;
}

// ----- EDITING -----
// Cell editing in the webview (contract §10, D-024..D-026, D-067). The host is the authority: the grid only shows a typed
// value at once (the OVERLAY: cell text by position, drawn over the cached rows, never written into them) and asks.
// - One `edit` message per user action; one in flight per panel. Later edits (and Ctrl+Z / Ctrl+Y / Ctrl+S commands) wait
//   in G.sendQueue in the order they were made and are sent after the editResult, re-based on its version.
// - editResult accepted: the host's rows (`patches`) replace the overlay. Rejected: the overlay entries of that edit go and
//   the reason is shown in the status line (never the error page). A `patch` / `invalidate` from another source drops
//   the queued edits ("The file changed; your last change was not applied.") and the overlay.
// - The cell editor box (CELL TEXT BOX) and the formula bar are two views of ONE edit: the box's text is the truth.
// - The webview keeps no undo history: Ctrl+Z / Ctrl+Y on the grid go to VS Code (document undo).

/** Most cells an optimistic overlay is kept for (a bigger paste / clear waits for the host's rows). */
const OVERLAY_MAX_CELLS = 20000;
/** Most cells of one setCells (the host's limit, parseWebviewMessage). */
const EDIT_MAX_CELLS = 1000000;

/** @typedef {Extract<WebviewMessage, { type: 'command' }>} CommandMessage */

// ----- EDITING: overlay -----

/**
 * The pending texts of one row of a sheet (column -> text), or undefined.
 * @param {number} sheet @param {number} r
 * @returns {Map<number, string> | undefined}
 */
function getRowOverlay(sheet, r) {
  const g = G;
  if (!g || !g.overlay || g.overlay.size === 0) return undefined; // (the unit tests stub a grid without an overlay)
  return g.overlay.get(sheet)?.get(r);
}

/**
 * The text a pending edit put in a cell (what the grid shows until the host's rows arrive), or undefined.
 * @param {number} sheet @param {number} r @param {number} c
 * @returns {string | undefined}
 */
function getCellOverlay(sheet, r, c) {
  return getRowOverlay(sheet, r)?.get(c);
}

/** @param {number} sheet @param {number} r @param {number} c @param {string} text */
function setCellOverlay(sheet, r, c, text) {
  const g = G;
  if (!g) return;
  let rows = g.overlay.get(sheet);
  if (!rows) g.overlay.set(sheet, (rows = new Map()));
  let cols = rows.get(r);
  if (!cols) rows.set(r, (cols = new Map()));
  cols.set(c, text);
  g.dataVersion++; // the cell painter repaints only when the data version changed
}

/**
 * Removes an overlay entry, but only while it still holds `text` (a newer pending text of the same cell stays).
 * @param {number} sheet @param {number} r @param {number} c @param {string} text
 */
function dropCellOverlay(sheet, r, c, text) {
  const rows = G?.overlay.get(sheet);
  const cols = rows?.get(r);
  if (!G || !rows || !cols || cols.get(c) !== text) return;
  cols.delete(c);
  if (cols.size === 0) rows.delete(r);
  if (rows.size === 0) G.overlay.delete(sheet);
  G.dataVersion++;
}

/**
 * A row's cells plus a text cell for every pending overlay text that has no cell yet (the cached row is never changed).
 * @param {CellData[]} cells sorted by column @param {Map<number, string>} pending
 * @returns {CellData[]}
 */
function withOverlayCells(cells, pending) {
  const extra = [];
  for (const [c, text] of pending) if (!findCell(cells, c)) extra.push(/** @type {CellData} */ ({ c, t: 's', v: text, w: text }));
  if (extra.length === 0) return cells;
  return [...cells, ...extra].sort((a, b) => a.c - b.c);
}

/** @param {SheetId | undefined} id @returns {number} the tab position of a sheet, -1 when it is not there */
function sheetIndexById(id) {
  return G && id !== undefined ? G.meta.sheets.findIndex((s) => s.id === id) : -1;
}

/** @param {Range[]} ranges @returns {number} the cells of the ranges (counted twice where they overlap) */
function rangesCellCount(ranges) {
  let n = 0;
  for (const rg of ranges) n += (rg.r1 - rg.r0 + 1) * (rg.c1 - rg.c0 + 1);
  return n;
}

/**
 * Drops the overlay entries a (finished or dropped) intent made.
 * @param {EditIntent} intent
 */
function dropIntentOverlay(intent) {
  if (!G || G.overlay.size === 0) return;
  if (intent.kind === 'setCells') {
    const sheet = sheetIndexById(intent.sheetId);
    if (sheet >= 0) for (const [r, c, text] of intent.cells) dropCellOverlay(sheet, r, c, text);
  } else if (intent.kind === 'clear') {
    const sheet = sheetIndexById(intent.sheetId);
    if (sheet < 0 || rangesCellCount(intent.ranges) > OVERLAY_MAX_CELLS) return;
    for (const rg of intent.ranges) for (let r = rg.r0; r <= rg.r1; r++) for (let c = rg.c0; c <= rg.c1; c++) dropCellOverlay(sheet, r, c, '');
  }
}

// ----- EDITING: state -----

/** Can the user change cells now? The host decides (editState); the webview only follows it. */
function isCellEditable() {
  const g = G;
  if (!g || g.sheet < 0 || !g.editState || !g.editState.editable) return false;
  if (g.editState.kinds && !g.editState.kinds.includes('setCells')) return false;
  return g.meta.sheets[g.sheet]?.id !== undefined;
}

let readOnlySaidAt = 0;

/** A key that would change a cell in a read-only grid: say why nothing happens (at most every 5 s; the status is a live region). */
function sayReadOnly() {
  const now = Date.now();
  if (!G || now - readOnlySaidAt < 5000) return;
  readOnlySaidAt = now;
  const reason = G.editState?.reason;
  setStatusMessage(reason ? `This view is read-only: ${reason}` : 'This view is read-only.', 'info');
}

/** Delete / Backspace need the `clear` intent. */
function canClear() {
  return isCellEditable() && (!G?.editState?.kinds || G.editState.kinds.includes('clear'));
}

/** The error literals, numbers, dates, times and booleans Excel reads from typed text (parseCellInput in sheet.ts; wider is harmless). */
const TYPED_VALUE_RE = /^\s*(?:true|false|#(?:NULL!|DIV\/0!|VALUE!|REF!|NAME\?|NUM!|N\/A)|\(?[+-]?\$?[+-]?(?:(?:\d{1,3}(?:,\d{3})+|\d+)(?:\.\d*)?|\.\d+)(?:[eE][+-]?\d+)?%?\)?|\d{4}-\d{1,2}-\d{1,2}(?:[ T]\d{1,2}:\d{2}.*)?|\d{1,2}\/\d{1,2}\/\d{2,4}(?: \d{1,2}:\d{2}.*)?|\d{1,2}:\d{2}(?::\d{2})?(?:\s?[AaPp][Mm])?)\s*$/i;

/**
 * xlsx: would this stored TEXT turn into something else when it is typed back in (a formula, a number, a date, TRUE,
 * an error, or an apostrophe that Excel eats)? Then the editor shows it with a leading apostrophe, Excel's text mark.
 * @param {string} text
 */
function textReadsAsValue(text) {
  if (text === '') return false;
  if (text.startsWith('=') || text.startsWith("'")) return true;
  return /\d|true|false|#/i.test(text) && TYPED_VALUE_RE.test(text);
}

/**
 * The text an edit of the cell starts with: a pending overlay text, else the cell's raw value or =formula (never the
 * display text). xlsx text that would read as something else gets the apostrophe (`'007`, `'=A1`).
 * @param {SheetView} view @param {number} r @param {number} c @param {CellData | null | undefined} cell
 */
function editStartText(view, r, c, cell) {
  const over = getCellOverlay(view.index, r, c);
  if (over !== undefined) return over;
  const text = cell ? rawValue(cell) : '';
  return G?.kind === 'sheet' && cell && cell.t === 's' && !cell.f && textReadsAsValue(text) ? `'${text}` : text;
}

/** Applies a new edit state: formula bar, status bar, banner button; an open editor goes when editing is off. @param {EditStateMessage} msg */
function onEditState(msg) {
  const g = G;
  if (!g) return;
  const could = isCellEditable();
  const had = !!g.editState;
  g.editState = msg.state;
  g.readOnly = !msg.state.editable;
  if (!isCellEditable()) {
    closeCellBox('notEditable');
    // Said once, when editing stops while the view is open (the reason is also the status bar's tooltip).
    if (could && msg.state.reason) setStatusMessage(msg.state.reason, 'warn');
  } else if (had && !could) {
    // Said once when editing starts in an open view ("Edit anyway", the setting turned on): the live status tells screen readers.
    setStatusMessage('Editing is on.', 'info');
  }
  updateEditUi();
}

/** Read-only / Ready in the status bar, the formula bar's editability and the banner's "Edit anyway" button. */
function updateEditUi() {
  const g = G;
  if (!g) return;
  const state = g.editState;
  const editable = isCellEditable();
  g.dom.scroller.setAttribute('aria-readonly', String(!editable)); // screen readers announce the real state
  const mode = g.dom.statusMode;
  if (mode) {
    mode.textContent = editable ? 'Ready' : 'Read-only';
    mode.classList.toggle('fv-status-ro', !editable);
    mode.title = editable ? '' : state?.reason ? `This view is read-only: ${state.reason}` : 'This view is read-only';
  }
  const fx = g.dom.formulaBar.querySelector('.fv-fx');
  if (fx) fx.setAttribute('title', editable ? 'Cell value or formula' : 'Cell value or formula (read-only)');
  updateBanner(g.bannerText, state?.canEditAnyway);
  updateFormulaBar();
  updateFindBar();
}

// ----- EDITING: sending -----

let nextEditId = 1;

/**
 * Asks the host for one edit (one user action). Sent at once, or after the edit in flight.
 * @param {EditIntent} intent @param {'save'} [then]
 */
function sendEdit(intent, then) {
  const g = G;
  if (!g || hitsFilterHidden(intent)) return;
  markCopied(null);
  if (drawnPoint && movePending()) drawnEdits.add(nextEditId);
  enqueueSend({ type: 'edit', editId: nextEditId++, baseVersion: g.version, intent, ...(then ? { then } : {}) });
}

/**
 * (0.2.2) What the view showed at once for an edit (a tab name, a column width), by editId: one undo per target (key)
 * that puts back the value shown before the edit, run when the host refuses the edit or it is dropped; `after` redraws.
 * @type {Map<number, { parts: Map<string, () => void>, after: () => void }>}
 */
const editRollback = new Map();

/**
 * Sends an edit whose change the view already shows; each part puts one target back when the host refuses the edit.
 * @param {EditIntent} intent @param {[string, () => void][]} parts [target key, undo] @param {() => void} after @param {'save'} [then]
 */
function sendUiEdit(intent, parts, after, then) {
  const id = nextEditId;
  sendEdit(intent, then);
  if (nextEditId !== id) editRollback.set(id, { parts: new Map(parts), after });
}

/** @param {number} editId @param {boolean} refused run the edit's rollback (refused / dropped) or forget it (applied) */
function settleRollback(editId, refused) {
  const e = editRollback.get(editId);
  editRollback.delete(editId);
  if (!refused || !e) return;
  // Edits settle in send order, so every edit left here is later. A later edit of the same target saved THIS edit's
  // value as its "before": it gets this edit's older value instead (else two refusals end on a value the file never had).
  const later = [...editRollback.values()];
  let ran = false;
  for (const [key, undo] of e.parts) {
    const next = later.find((x) => x.parts.has(key));
    if (next) next.parts.set(key, undo);
    else {
      undo();
      ran = true;
    }
  }
  if (ran) e.after();
}

/** A document command, in order with the edits (D-067: a Ctrl+Z pressed while an edit is in flight undoes THAT edit). @param {'undo' | 'redo' | 'save'} id */
function sendCommand(id) {
  enqueueSend({ type: 'command', id });
}

/** @param {EditMessage | CommandMessage} msg */
function enqueueSend(msg) {
  if (!G) return;
  G.sendQueue.push(msg);
  pumpSendQueue();
}

/** Sends queued messages until an edit is in flight (re-based on the latest version). */
function pumpSendQueue() {
  const g = G;
  while (g && !g.inFlightEdit && g.sendQueue.length > 0) {
    const msg = g.sendQueue.shift();
    if (!msg) break;
    if (msg.type === 'edit') {
      msg.baseVersion = g.version;
      g.inFlightEdit = msg;
    }
    post(msg);
  }
}

// ----- EDITING: own moves -----
// (0.2.2) After an accepted structural edit the host sends this panel `editResult`, then `invalidate` with the edit's id.
// The user goes on working meanwhile (Insert row, then types at once; five quick clicks on Insert row). The keyboard and
// the toolbar act on the selection, which keeps its position: such edits stay as they are, like in Excel. An edit of a
// cell the user pointed at in the old drawing (a click, F2) follows that cell; when that is not possible it is dropped
// with a message.

/** Kinds after which the host sends this panel its own `invalidate`. @type {ReadonlySet<EditKind>} */
const MOVE_KINDS = new Set(/** @type {EditKind[]} */ (['insertRows', 'deleteRows', 'insertCols', 'deleteCols', 'sort', 'replaceAll', 'sheetAdd', 'sheetRename', 'sheetDelete', 'sheetDuplicate', 'sheetMove']));
/** Kinds with cell positions: a queued one that points at the old drawing is dropped (setCells: moved). @type {ReadonlySet<EditKind>} */
const POSITION_KINDS = new Set(/** @type {EditKind[]} */ (['clear', 'insertRows', 'deleteRows', 'insertCols', 'deleteCols', 'sort', 'style', 'merge', 'unmerge', 'resize']));

/** The accepted structural edit whose `invalidate` comes next. @type {{ editId: number, intent: EditIntent } | null} */
let ownMove = null;
/** The selection was made with the mouse while a structural edit was on its way: it points at the old drawing. */
let drawnPoint = false;
/** Queued edits (editId) that point at the old drawing. @type {Set<number>} */
const drawnEdits = new Set();

/** Is a structural edit of this panel sent or queued, or its new drawing not here yet? */
function movePending() {
  const g = G;
  if (!g || g.kind !== 'sheet') return false;
  return !!ownMove || [g.inFlightEdit, ...g.sendQueue].some((m) => !!m && m.type === 'edit' && MOVE_KINDS.has(m.intent.kind));
}

/** Where the cell (r, c) of the sheet of `move` is after it; null = deleted, or not known (sort). @param {EditIntent} move @param {number} r @param {number} c @returns {Cell | null} */
function movedCell(move, r, c) {
  switch (move.kind) {
    case 'insertRows':
      return { r: r >= move.at ? r + move.count : r, c };
    case 'insertCols':
      return { r, c: c >= move.at ? c + move.count : c };
    case 'deleteRows':
      return r < move.at ? { r, c } : r < move.at + move.count ? null : { r: r - move.count, c };
    case 'deleteCols':
      return c < move.at ? { r, c } : c < move.at + move.count ? null : { r, c: c - move.count };
    case 'sort':
      return r >= move.range.r0 + (move.header ? 1 : 0) && r <= move.range.r1 && c >= move.range.c0 && c <= move.range.c1 ? null : { r, c };
    default:
      return { r, c };
  }
}

/** A queued edit that points at the drawing before `move`, changed to follow its cells; null = it cannot. @param {EditIntent} it @param {EditIntent} move @returns {EditIntent | null} */
function movedIntent(it, move) {
  if (!('sheetId' in it) || !('sheetId' in move) || it.sheetId !== move.sheetId || !POSITION_KINDS.has(move.kind)) return it;
  if (it.kind !== 'setCells') return POSITION_KINDS.has(it.kind) ? null : it;
  /** @type {[number, number, string][]} */
  const cells = [];
  for (const [r, c, text] of it.cells) {
    const p = movedCell(move, r, c);
    if (!p) return null;
    cells.push([p.r, p.c, text]);
  }
  return { ...it, cells };
}

/** The structural edit `editId` was accepted: the queued edits that point at the old drawing follow it. @param {number} editId @param {EditIntent} move */
function moveQueuedEdits(editId, move) {
  const g = G;
  if (!g || g.kind !== 'sheet' || !MOVE_KINDS.has(move.kind)) return;
  ownMove = { editId, intent: move };
  let lost = 0;
  g.sendQueue = g.sendQueue.filter((msg) => {
    if (msg.type !== 'edit' || !drawnEdits.has(msg.editId)) return true;
    const next = movedIntent(msg.intent, move);
    if (next) {
      msg.intent = next;
      if (editorDraft?.editId === msg.editId && next.kind === 'setCells') [editorDraft.r, editorDraft.c] = next.cells[0];
      return true;
    }
    lost++;
    drawnEdits.delete(msg.editId);
    dropIntentOverlay(msg.intent);
    settleRollback(msg.editId, true);
    return false;
  });
  if (lost) setStatusMessage('The cells moved before your next change; that change was not applied. Do it again.', 'warn');
}

/** The texts a queued edit shows before the host answers (the overlay was cleared). @param {EditIntent} intent */
function showIntentOverlay(intent) {
  if (intent.kind !== 'setCells' && !(intent.kind === 'clear' && intent.what === 'contents')) return;
  const sheet = sheetIndexById(intent.sheetId);
  if (sheet < 0) return;
  if (intent.kind === 'setCells') {
    if (intent.cells.length <= OVERLAY_MAX_CELLS) for (const [r, c, text] of intent.cells) setCellOverlay(sheet, r, c, text);
  } else if (rangesCellCount(intent.ranges) <= OVERLAY_MAX_CELLS) {
    for (const rg of intent.ranges) for (let r = rg.r0; r <= rg.r1; r++) for (let c = rg.c0; c <= rg.c1; c++) setCellOverlay(sheet, r, c, '');
  }
}

/**
 * Keeps an open cell editor through the invalidate of this panel's own structural edit: the box stays in the page (focus,
 * caret and IME too) while the grid is rebuilt; releaseCellBox places it again. null = there is none, or its cell is gone.
 * @param {EditIntent} move @param {WorkbookMeta} meta @returns {CellBox | null}
 */
function holdCellBox(move, meta) {
  const box = G?.cellBox;
  const id = box && box.mode !== 'view' ? G?.meta.sheets[box.sheet]?.id : undefined;
  if (!box || id === undefined) return null;
  const sheet = meta.sheets.findIndex((s) => s.id === id);
  const here = 'sheetId' in move && move.sheetId === id;
  const at = here && box.drawn ? movedCell(move, box.r, box.c) : { r: box.r, c: box.c };
  if (sheet < 0 || !at) return null;
  box.sheet = sheet;
  [box.r, box.c] = [at.r, at.c];
  // Another cell may be at this position now: its text is compared with once it is loaded (fillCellBox); until then any text counts as changed.
  if (!box.drawn) box.initialValue = '\u0000';
  box.loaded = false;
  box.held = true;
  return box;
}

/** @param {CellBox} box */
function releaseCellBox(box) {
  const g = G;
  box.held = false;
  if (!g || g.cellBox !== box) return;
  const view = activeView();
  const a = view.sel.active;
  if (box.drawn && (a.r !== box.r || a.c !== box.c)) selectRange(view, { r0: box.r, c0: box.c, r1: box.r, c1: box.c });
  box.el.setAttribute('aria-label', `${colName(box.c)}${box.r + 1} cell text`);
  syncFormulaFromBox();
  relayoutSoon();
}

// ----- EDITING: new sheet -----
// (0.2.2) "+", Insert sheet and Duplicate open the new sheet when the host has it, which can take a second while a save
// runs. Keys pressed before that belong to the new sheet (Excel shows it at once), so they wait and run there. A click
// on a cell or tab, an edit or another box means that the user went on elsewhere: then the sheet does not open.

/** The sheet this panel waits for. `sheet` / `sel`: what was active when it was asked for. @type {{ editId: number, sheet: SheetId | undefined, sel: Selection, keys: KeyboardEventInit[] } | null} */
let newSheet = null;

const NOT_OPEN_YET = 'The new sheet is not open yet. Do it again.';

/** @param {EditIntent} intent  sheetAdd or sheetDuplicate */
function addNewSheet(intent) {
  const g = G;
  if (!g) return;
  g.dom.scroller.focus({ preventScroll: true }); // before the edit: an open editor commits first
  if (newSheet?.keys.length && newSheetWaits()) return setStatusMessage(NOT_OPEN_YET, 'info');
  const editId = nextEditId;
  sendEdit(intent);
  if (nextEditId === editId) return;
  newSheet = { editId, sheet: undefined, sel: activeView().sel, keys: [] };
  keepNewSheet();
}

/** Is a new sheet on its way, and the user still where it was asked for? */
function newSheetWaits() {
  const g = G;
  const n = newSheet;
  if (!g || !n || g.sheet < 0 || g.cellBox) return false;
  const edits = [g.inFlightEdit, ...g.sendQueue].filter((m) => m?.type === 'edit');
  const at = edits.findIndex((m) => m?.type === 'edit' && m.editId === n.editId);
  if ((at < 0 && ownMove?.editId !== n.editId) || at < edits.length - 1) return false; // gone, or another edit after it
  const focus = document.activeElement;
  return n.sheet !== undefined && g.meta.sheets[g.sheet]?.id === n.sheet && activeView().sel === n.sel && (!focus || focus === document.body || focus === g.dom.scroller);
}

/** An earlier edit of this panel changed the drawing, not the user: the new sheet still opens. */
function keepNewSheet() {
  if (!G || !newSheet || G.sheet < 0) return;
  newSheet.sheet = G.meta.sheets[G.sheet]?.id;
  newSheet.sel = activeView().sel;
}

/** A key on the grid while a new sheet is on its way: kept for it, or refused when it cannot wait. @param {KeyboardEvent} e @returns {boolean} true when handled */
function holdKey(e) {
  const n = newSheet;
  if (!n || !newSheetWaits()) return false;
  const ctrl = e.ctrlKey || e.metaKey;
  const plain = !ctrl && !e.altKey;
  const k = e.key.toLowerCase();
  const typed = editStartKey(e);
  if (typed || (plain && /^( |Enter|Tab|Backspace|Delete|Escape)$/.test(e.key)) || (n.keys.length && ctrl && !e.altKey && !e.shiftKey && k === 's')) {
    n.keys.push({ key: e.key, code: e.code, shiftKey: e.shiftKey, ctrlKey: e.ctrlKey, altKey: e.altKey, metaKey: e.metaKey, modifierAltGraph: e.getModifierState('AltGraph') });
    setStatusMessage('Adding the sheet…', 'info', 0);
  } else if (typed === '' || (plain && e.key === 'F2') || (ctrl && ['v', 'x', 'b', 'i', 'u'].includes(k)) || (e.altKey && e.key === 'ArrowDown') || (n.keys.length && (/^(Arrow|Page|Home|End|Enter|Backspace|Delete)/.test(e.key) || (ctrl && (k === 'z' || k === 'y'))))) {
    setStatusMessage(NOT_OPEN_YET, 'info');
  } else return false;
  e.preventDefault();
  e.stopPropagation();
  return true;
}

/** The new sheet is open: the keys that waited for it run now. @param {KeyboardEventInit[]} keys */
function replayKeys(keys) {
  for (const init of keys) {
    if (!G) return;
    const el = G.cellBox?.el;
    const key = init.key ?? '';
    // Text for an open editor (the caret is at the end): a script's key event types nothing.
    if (el && (key === 'Backspace' || (key.length <= 2 && !(init.ctrlKey && key.toLowerCase() === 's')))) {
      el.value = key === 'Backspace' ? [...el.value].slice(0, -1).join('') : el.value + key;
      onCellBoxInput(el);
    } else if ((el ?? G.dom.scroller).dispatchEvent(new KeyboardEvent('keydown', { ...init, bubbles: true, cancelable: true })) && init.ctrlKey) sendCommand('save');
  }
}

/** Drops the queued edits (and their overlay) because the file changed under them; a command that waited goes too. */
function dropQueuedEdits() {
  const g = G;
  if (!g || g.sendQueue.length === 0) return;
  let edits = 0;
  for (const msg of g.sendQueue) {
    if (msg.type !== 'edit') continue;
    edits++;
    dropIntentOverlay(msg.intent);
    settleRollback(msg.editId, true);
  }
  if (newSheet && g.sendQueue.some((m) => m.type === 'edit' && m.editId === newSheet?.editId)) newSheet = null;
  g.sendQueue = [];
  drawnEdits.clear();
  if (edits > 0) setStatusMessage('The file changed; your last change was not applied.', 'warn');
  scheduleRender();
}

/** @param {EditResultMessage} msg */
function onEditResult(msg) {
  const g = G;
  if (!g) return;
  const sent = g.inFlightEdit;
  if (!sent || sent.editId !== msg.editId) return;
  const waits = newSheetWaits();
  g.inFlightEdit = null;
  if (!msg.accepted && newSheet?.editId === msg.editId) newSheet = null;
  g.version = Math.max(g.version, msg.version);
  drawnEdits.delete(msg.editId);
  settleRollback(msg.editId, !msg.accepted);
  if (msg.accepted) {
    if (msg.sheets) for (const sm of msg.sheets) applySheetMeta(sm);
    if (msg.patches) applyPatches(msg.patches);
    if (msg.stale) applyStale(msg.stale);
    dropIntentOverlay(sent.intent);
    if (msg.select) selectResult(msg.select);
    // Delete and paste change cells the user may not see: the live status says it was done (typing says nothing).
    const it = sent.intent;
    if (it.kind === 'clear') setStatusMessage(it.what === 'formats' ? 'Cleared the formats.' : it.what === 'all' ? 'Cleared the contents and the formats.' : 'Cleared.', 'info');
    else if (it.kind === 'setCells' && it.cells.length > 1) setStatusMessage(`Changed ${formatCount(it.cells.length)} cells.`, 'info');
    else if (STRUCTURE_DONE[it.kind]) setStatusMessage(structureDoneText(it), 'info');
    else if (it.kind === 'replaceAll') setStatusMessage(replaceAllDoneText(msg.editId, msg.replaced), 'info');
    else if (toolDoneText(it)) setStatusMessage(toolDoneText(it), 'info');
    moveQueuedEdits(msg.editId, it);
    findDataChanged();
  } else {
    dropIntentOverlay(sent.intent);
    const [text, title] = refusalText(msg.reason || 'The change was not applied.', msg.where);
    lastRejectReason = text;
    setStatusMessage(text, 'warn', 0, title);
    reopenRejectedDraft(msg.editId);
    if (sent.intent.kind === 'sheetRename') reopenRefusedRename(sent.intent);
  }
  // The host may have asked a question: when VS Code's dialog closes, the focus can stay outside this frame.
  if ((sent.intent.kind === 'merge' || sent.intent.kind === 'sheetDelete') && !document.hasFocus() && (document.activeElement === g.dom.scroller || document.activeElement === document.body)) g.dom.scroller.focus({ preventScroll: true });
  if (waits) keepNewSheet();
  scheduleRender();
  updateFormulaBar();
  scheduleStats();
  pumpSendQueue();
}

/**
 * The status text of a refused edit with the first places the host names, and its tooltip with all of them.
 * @param {string} reason @param {string[]} [where] places, or "+3 more" @returns {[string, string]}
 */
function refusalText(reason, where = []) {
  /** @type {string[]} */
  const places = [];
  let more = 0;
  for (const w of where) {
    const n = /^\+(\d+) more$/.exec(w);
    if (n) more += Number(n[1]);
    else if (!reason.includes(w) && !places.includes(w)) places.push(w);
  }
  if (!places.length) return [reason, reason];
  /** @param {number} n */
  const list = (n) => {
    const rest = Math.max(0, places.length - n) + more;
    return `${reason} Where: ${places.slice(0, n).join(', ')}${rest ? `, +${rest} more` : ''}.`;
  };
  return [list(3), list(places.length)];
}

/** A patch from another source (another panel, undo / redo, recalc). @param {PatchMessage} msg */
function onPatch(msg) {
  const g = G;
  if (!g || msg.version < g.version) return;
  g.version = msg.version;
  dropDoneText();
  markCopied(null);
  dropQueuedEdits();
  findDataChanged();
  if (msg.styles) mergeStyles(msg.styles);
  if (msg.sheets) for (const sm of msg.sheets) applySheetMeta(sm);
  if (msg.patches) applyPatches(msg.patches);
  if (msg.stale) applyStale(msg.stale);
  scheduleRender();
  updateFormulaBar();
  scheduleStats();
}

/**
 * Rows the host changed but did not send (a big edit): their blocks leave the row cache (and their requests in flight are
 * forgotten), so the next frame asks the host for the ones that are shown. A block drawn before its rows arrive shows the
 * "Loading rows" placeholder, never the old values.
 * @param {{ sheetId: SheetId, start: number, end: number }[]} ranges
 */
function applyStale(ranges) {
  const g = G;
  if (!g) return;
  for (const range of ranges) {
    const sheet = sheetIndexById(range.sheetId);
    if (sheet < 0 || !(range.end > range.start)) continue;
    const first = Math.floor(range.start / BLOCK_ROWS);
    const last = Math.floor((range.end - 1) / BLOCK_ROWS);
    for (let b = first; b <= last; b++) {
      const key = blockKey(sheet, b);
      rowCache.blocks.delete(key);
      rowCache.inflight.delete(key);
    }
  }
  g.dataVersion++;
}

/**
 * Puts the host's rows into the row cache: rows [start, end) of a patch are replaced (a row that is not in `rows` is now
 * empty). Blocks that are not loaded stay so (they are fetched later, with the new data).
 * @param {RowsPatch[]} patches
 */
function applyPatches(patches) {
  const g = G;
  if (!g) return;
  for (const patch of patches) {
    const sheet = sheetIndexById(patch.sheetId);
    if (sheet < 0) continue;
    mergeStyles(patch.styles);
    /** @type {Map<number, RowData>} */
    const byRow = new Map();
    for (const row of patch.rows) byRow.set(row.r, row);
    const first = Math.floor(patch.start / BLOCK_ROWS);
    const last = Math.floor((patch.end - 1) / BLOCK_ROWS);
    for (let b = first; b <= last; b++) {
      const block = rowCache.blocks.get(blockKey(sheet, b));
      if (!block) continue;
      for (let i = 0; i < BLOCK_ROWS; i++) {
        const r = b * BLOCK_ROWS + i;
        if (r >= patch.start && r < patch.end) block[i] = byRow.get(r);
      }
    }
  }
  g.dataVersion++;
}

/**
 * A sheet's new meta from a `patch` (used range grown by an edit, merges, size): replaces it by id; the row cache stays.
 * @param {SheetMeta} sm
 */
function applySheetMeta(sm) {
  const g = G;
  const index = sheetIndexById(sm.id);
  if (!g || index < 0) return;
  g.meta.sheets[index] = sm;
  if (sm.state === 'visible') g.revealed.delete(index);
  else if (index === g.sheet && !g.revealed.has(index)) {
    // The active sheet was hidden: the next visible one opens, else the one before it (Excel).
    const next = g.meta.sheets.findIndex((s, i) => i > index && s.state === 'visible');
    const to = next >= 0 ? next : g.meta.sheets.reduce((last, s, i) => (i < index && s.state === 'visible' ? i : last), -1);
    if (to >= 0) {
      activateSheet(to);
      return;
    }
  }
  const view = g.views.get(index);
  if (view) {
    view.meta = sm;
    view.mergeIndex = buildMergeIndex(sm.merges);
    view.maxR = Math.max(MAX_ROWS, sm.rowCount);
    view.maxC = Math.max(MAX_COLS, sm.colCount);
    const top = index === g.sheet && view.L ? virtualScrollTop() : view.scrollTop;
    const left = index === g.sheet ? g.dom.scroller.scrollLeft : view.scrollLeft;
    view.L = null;
    if (index === g.sheet) {
      applyLayout(view);
      setVirtualScroll(view, top, left);
      g.dom.scroller.setAttribute('aria-rowcount', String(view.maxR));
      g.dom.scroller.setAttribute('aria-colcount', String(view.maxC));
      g.selVersion++;
      // A merge can cover the active cell (a range selected from right to left): its top-left cell is the active one.
      const { active, ranges } = view.sel;
      const m = masterOf(view, active.r, active.c);
      if (m.r !== active.r || m.c !== active.c) {
        const last = ranges[ranges.length - 1];
        setSelection(view, ranges, m, { anchor: m, cursor: { r: last.r1, c: last.c1 }, reveal: null });
      }
    }
  }
  renderTabs();
}

/** The host's choice of selection after an edit (a paste over merged cells). @param {{ sheetId: SheetId, range: Range }} sel */
function selectResult(sel) {
  const g = G;
  if (!g || sheetIndexById(sel.sheetId) !== g.sheet) return;
  selectRange(activeView(), sel.range);
}

/** Selects one range, the active cell at its top-left corner. @param {SheetView} view @param {Range} rg */
function selectRange(view, rg) {
  const from = { r: rg.r0, c: rg.c0 };
  setSelection(view, [{ r0: rg.r0, c0: rg.c0, r1: rg.r1, c1: rg.c1 }], from, { anchor: from, cursor: { r: rg.r1, c: rg.c1 }, reveal: null });
}

// ----- EDITING: cells -----

/**
 * A committed cell text: shown at once, sent to the host. The same text as the cell had sends nothing (Enter without a
 * change); Ctrl+S (`then: 'save'`) then only saves.
 * @param {number} sheet @param {number} r @param {number} c @param {string} text @param {string} original @param {'save'} [then]
 */
function submitCellText(sheet, r, c, text, original, then) {
  const g = G;
  if (!g) return;
  const sheetId = g.meta.sheets[sheet]?.id;
  if (text === original || sheetId === undefined) {
    if (then === 'save') sendCommand('save');
    return;
  }
  setCellOverlay(sheet, r, c, text);
  scheduleRender();
  sendEdit({ kind: 'setCells', sheetId, cells: [[r, c, text]] }, then);
  editorDraft = { editId: nextEditId - 1, sheet, r, c, text };
}

/** The last text committed from the editor: a rejected edit opens the editor again with it (Excel keeps the editor open). @type {{ editId: number, sheet: number, r: number, c: number, text: string } | null} */
let editorDraft = null;

/** The host's reason for the last refused edit (B4 appends to it when the refused text is not reopened). */
let lastRejectReason = '';

/** The host refused the editor's text: open the editor on that cell again with the text, unless the user moved on. @param {number} editId */
function reopenRejectedDraft(editId) {
  const g = G;
  const d = editorDraft;
  if (!g || !d || d.editId !== editId) return;
  editorDraft = null;
  if (g.cellBox || g.sheet !== d.sheet || !isCellEditable()) return;
  // 0.2.1 B4: a slow rejection must not steal the focus: when it is in another control (name box, formula bar, tabs), the user moved on.
  const focus = document.activeElement;
  if (focus && focus !== document.body && !g.dom.scroller.contains(focus)) {
    setStatusMessage(`${lastRejectReason} The text you typed was not kept.`, 'warn');
    return;
  }
  const view = activeView();
  selectRange(view, { r0: d.r, c0: d.c, r1: d.r, c1: d.c });
  openCellBox(view, d.r, d.c, { mode: 'replace', text: d.text });
}

/** Delete / Backspace: clear the contents of the selection, one edit for all of its ranges. @param {SheetView} view */
function clearSelectionContents(view) {
  const sheetId = view.meta.id;
  if (sheetId === undefined || !canClear()) return;
  const ranges = view.sel.ranges.map((rg) => ({ r0: rg.r0, c0: rg.c0, r1: rg.r1, c1: rg.c1 }));
  if (hitsFilterHidden({ kind: 'clear', sheetId, ranges, what: 'contents' })) return; // before the overlay shows it
  if (ranges.length > 1000) {
    setStatusMessage('This change is too large (max 1,000 ranges).', 'warn');
    return;
  }
  if (rangesCellCount(ranges) <= OVERLAY_MAX_CELLS) {
    for (const rg of ranges) for (let r = rg.r0; r <= rg.r1; r++) for (let c = rg.c0; c <= rg.c1; c++) setCellOverlay(view.index, r, c, '');
  }
  scheduleRender();
  updateFormulaBar();
  sendEdit({ kind: 'clear', sheetId, ranges, what: 'contents' });
}

/**
 * The text a key press starts an edit with ('' = an IME or dead key: the browser types it into the box that now has
 * the focus), or null when the key is not for typing. AltGr characters (Ctrl+Alt on Windows) count as typing.
 * @param {KeyboardEvent} e
 * @returns {string | null}
 */
function editStartKey(e) {
  if (e.key === 'Process' || e.key === 'Dead' || e.keyCode === 229) return '';
  const altGr = e.getModifierState('AltGraph');
  if (e.metaKey || ((e.ctrlKey || e.altKey) && !altGr)) return null;
  if ([...e.key].length !== 1) return null;
  if (e.key === ' ' && e.shiftKey) return null; // Shift+Space selects the row
  return e.key;
}

// ----- EDITING: formula bar -----
// The formula bar is the second editor of the same cell: focusing it opens the editor box over the cell (without taking
// the focus); typing in either one changes both. Enter, Tab, Esc, Ctrl+S and blur work as in the box.

/** @param {boolean} editable */
function setFormulaEditable(editable) {
  const f = G?.dom.formula;
  if (!f) return;
  const want = editable ? 'plaintext-only' : null;
  if (f.getAttribute('contenteditable') !== want) {
    if (want) f.setAttribute('contenteditable', want);
    else f.removeAttribute('contenteditable');
  }
  f.setAttribute('aria-readonly', editable ? 'false' : 'true');
  if (editable) f.setAttribute('aria-multiline', 'true'); // Alt+Enter adds line breaks
  else f.removeAttribute('aria-multiline');
}

/** The text and look of the formula bar. @param {string} text @param {boolean} isFormula */
function setFormulaText(text, isFormula) {
  const f = G?.dom.formula;
  if (!f) return;
  if (f.textContent !== text) {
    f.textContent = text;
    f.title = text.length > 60 || text.includes('\n') ? text : '';
  }
  f.classList.toggle('fv-formula-f', isFormula);
}

/** The box's text goes to the formula bar (unless the user is typing there). */
function syncFormulaFromBox() {
  const g = G;
  const box = g?.cellBox;
  if (!g || !box || box.mode === 'view' || document.activeElement === g.dom.formula) return;
  setFormulaText(box.el.value, g.kind === 'sheet' && box.el.value.startsWith('='));
}

/** The formula bar's text goes to the open box. */
function onFormulaInput() {
  const g = G;
  const box = g?.cellBox;
  if (!g || !box || box.mode === 'view') return;
  box.el.value = g.dom.formula.textContent || '';
  noteDraftTyped();
  relayoutCellBox();
  g.dom.formula.classList.toggle('fv-formula-f', g.kind === 'sheet' && box.el.value.startsWith('='));
}

/**
 * Alt+Enter in the formula bar: a line break at the caret. insertLineBreak puts a real newline into a plaintext-only
 * contenteditable and keeps the caret after it (insertText does nothing for a newline there; a hand-made text node
 * leaves the caret before a trailing newline). It fires `input`, which copies the text to the editor box.
 */
function insertFormulaLineBreak() {
  document.execCommand('insertLineBreak');
}

/** Focus in the formula bar starts an edit of the active cell (Excel). */
function onFormulaFocus() {
  const g = G;
  if (!g || g.cellBox || !isCellEditable()) return;
  const view = activeView();
  const m = masterOf(view, view.sel.active.r, view.sel.active.c);
  openCellBox(view, m.r, m.c, { mode: 'edit', caretAtEnd: true, focus: false });
}

/** Focus left the formula bar: commit, unless the window lost it or it went to the editor box. @param {FocusEvent} e */
function onFormulaBlur(e) {
  const box = G?.cellBox;
  if (!G || !box || box.mode === 'view' || !document.hasFocus() || e.relatedTarget === box.el) return;
  closeCellBox('blur', false);
}

/** @param {KeyboardEvent} e */
function onFormulaKeyDown(e) {
  const g = G;
  if (!g || e.isComposing || e.keyCode === 229) return;
  const ctrl = e.ctrlKey || e.metaKey;
  const key = e.key.toLowerCase();
  const box = g.cellBox && g.cellBox.mode !== 'view' ? g.cellBox : null;
  if (box) {
    if (ctrl && !e.altKey && (key === 'z' || key === 'y')) {
      e.stopPropagation(); // the browser undoes the typing here (D-026); VS Code must not undo the document
      return;
    }
    if (ctrl && !e.altKey && !e.shiftKey && key === 's') {
      e.preventDefault();
      e.stopPropagation();
      endCellEdit('save', 0, 'save');
      return;
    }
    if (e.altKey && !ctrl && e.key === 'Enter') {
      e.preventDefault();
      e.stopPropagation();
      insertFormulaLineBreak();
      return;
    }
    if (!ctrl && !e.altKey && (e.key === 'Enter' || e.key === 'Tab')) {
      e.preventDefault();
      e.stopPropagation();
      endCellEdit(e.key === 'Enter' ? 'enter' : 'tab', e.shiftKey ? -1 : 1);
      return;
    }
    if (ctrl && !e.altKey && !e.shiftKey && e.key === 'Enter') {
      e.preventDefault();
      e.stopPropagation();
      endCellEdit('enter', 0); // Ctrl+Enter: commit, stay in the cell
      return;
    }
    if (e.key === 'Escape' && !ctrl && !e.altKey) {
      e.preventDefault();
      e.stopPropagation();
      cancelCellEdit();
      return;
    }
  } else if ((e.key === 'Escape' || e.key === 'Enter') && !ctrl && !e.altKey) {
    e.preventDefault();
    g.dom.scroller.focus({ preventScroll: true });
    return;
  }
  if (ctrl && !e.altKey && !e.shiftKey && key === 'a') {
    // Select all = the formula text, as in a text box (the page's select-all would take the whole view). Not passed on:
    // VS Code would run its own select-all on the page.
    e.preventDefault();
    e.stopPropagation();
    window.getSelection()?.selectAllChildren(g.dom.formula);
  }
}

// ----- EDITING: paste -----

/**
 * Ctrl+V on the grid (the editor box and the formula bar paste text natively). `text/html` (from Excel) is parsed into an
 * inert fragment that is never inserted (a table, cells as text), else `text/plain` is read as TSV. One setCells for
 * the whole block; a single copied cell fills a selection of several cells (Excel). Formulas in pasted HTML are not taken.
 * @param {ClipboardEvent} e
 */
function onGridPaste(e) {
  const g = G;
  const dt = e.clipboardData;
  if (!g || !dt || g.cellBox || !isCellEditable()) return;
  e.preventDefault();
  e.stopPropagation();
  if (newSheetWaits()) return setStatusMessage(NOT_OPEN_YET, 'info');
  const table = clipboardTable(dt);
  if (table === 'tooLarge') setStatusMessage(PASTE_TOO_LARGE, 'warn');
  else if (table && table.length > 0) pasteTable(activeView(), table);
}

const PASTE_TOO_LARGE = 'This change is too large (max 1,000,000 cells).';

/** @param {DataTransfer} dt @returns {string[][] | null | 'tooLarge'} */
function clipboardTable(dt) {
  const plain = dt.getData('text/plain');
  if (lastCopy && plain && clipboardKey(plain) === clipboardKey(lastCopy.text)) return lastCopy.values;
  const html = dt.getData('text/html');
  if (html && html.length <= 32 * 1024 * 1024) {
    try {
      // Parsed in a <template>: its content belongs to an inert document (nothing runs). Handler attributes and images are
      // cut from the markup first (inside tags only, text is untouched): even an inert parser reports them to the CSP.
      const tpl = document.createElement('template');
      tpl.innerHTML = html
        .replace(/<img\b[^>]*>/gi, '')
        .replace(/<[a-zA-Z][^>]*>/g, (tag) => tag.replace(/\s+on[a-zA-Z]+\s*=\s*(?:"[^"]*"|'[^']*'|[^\s>]*)/gi, ''));
      const table = tpl.content.querySelector('table');
      const grid = table ? htmlTableToGrid(table, textClasses(tpl.content)) : null;
      if (grid && grid.length > 0) return grid;
    } catch (err) {
      if (err instanceof RangeError && err.message === PASTE_TOO_LARGE) return 'tooLarge';
      // not parseable: the plain text below
    }
  }
  const text = dt.getData('text/plain');
  return text ? parseTsv(text) : null;
}

/**
 * Class names that Excel's HTML (its <style> block) marks as Text format (mso-number-format:"\@").
 * @param {ParentNode} root
 * @returns {Set<string>}
 */
function textClasses(root) {
  /** @type {Set<string>} */
  const out = new Set();
  for (const st of root.querySelectorAll('style')) {
    for (const m of (st.textContent || '').matchAll(/\.([\w-]+)\s*\{[^}]*mso-number-format\s*:\s*["']?\\?@/gi)) out.add(m[1].toLowerCase());
  }
  return out;
}

/**
 * The text to paste for one HTML table cell. A cell marked as text (x:str, or mso-number-format "\@" inline or by
 * class: FileStudio's and Excel's copy) stays text: spaces kept, an apostrophe when it would read as a value. A number
 * whose display text rounds it pastes its x:num value.
 * @param {Element} td @param {Set<string>} [textCls]
 */
function htmlPasteText(td, textCls) {
  const style = td.getAttribute('style') || '';
  const asText = td.hasAttribute('x:str') || /mso-number-format\s*:\s*["']?\\?@/i.test(style) || [...td.classList].some((c) => !!textCls?.has(c.toLowerCase()));
  const text = htmlCellText(td, asText);
  if (asText) return G?.kind === 'sheet' && textReadsAsValue(text) ? `'${text}` : text; // a CSV keeps typed text as it is
  const num = td.getAttribute('x:num');
  if (num) {
    const v = Number(num);
    if (Number.isFinite(v)) return exactNumberText(text, v, false) ?? text;
  }
  return text;
}

/**
 * Cell texts of an HTML table, spans expanded (a merged cell's text in its top-left cell, '' after it).
 * @param {HTMLTableElement} table @param {Set<string>} [textCls] classes marked as Text format
 * @returns {string[][]}
 */
function htmlTableToGrid(table, textCls) {
  /** @type {string[][]} */
  const out = [];
  const taken = new Set();
  let r = 0;
  let area = 0;
  for (const tr of table.rows) {
    let c = 0;
    out[r] ||= [];
    for (const td of tr.cells) {
      while (taken.has(r * 65536 + c)) c++;
      const rowSpan = clamp(td.rowSpan || 1, 1, 1000);
      const colSpan = clamp(td.colSpan || 1, 1, 1000);
      // Spans are counted before they are expanded: a crafted table must not freeze the view before the size check.
      if ((area += rowSpan * colSpan) > EDIT_MAX_CELLS) throw new RangeError(PASTE_TOO_LARGE);
      for (let i = 0; i < rowSpan; i++) {
        out[r + i] ||= [];
        for (let j = 0; j < colSpan; j++) {
          out[r + i][c + j] = i === 0 && j === 0 ? htmlPasteText(td, textCls) : '';
          if (i || j) taken.add((r + i) * 65536 + c + j);
        }
      }
      c += colSpan;
    }
    r++;
  }
  const rows = out.length;
  for (let i = 0; i < rows; i++) {
    const row = out[i] || (out[i] = []);
    for (let j = 0; j < row.length; j++) if (row[j] === undefined) row[j] = '';
  }
  return out;
}

/**
 * The text of a table cell as the page would show it: runs of white space are one space, <br> and blocks are line breaks.
 * `keepEnds`: a text cell keeps its leading and trailing spaces.
 * @param {Element} td @param {boolean} [keepEnds]
 */
function htmlCellText(td, keepEnds = false) {
  let out = '';
  /** @param {Node} node */
  const walk = (node) => {
    for (const n of node.childNodes) {
      if (n.nodeType === Node.TEXT_NODE) out += (n.textContent || '').replace(/[ \t\r\n\f ]+/g, ' ');
      else if (n instanceof HTMLElement) {
        if (n.tagName === 'SCRIPT' || n.tagName === 'STYLE') continue;
        if (n.tagName === 'BR') out += '\n';
        else {
          if (/^(P|DIV|LI)$/.test(n.tagName) && out !== '' && !out.endsWith('\n')) out += '\n';
          walk(n);
        }
      }
    }
  };
  walk(td);
  const lines = out.replace(/ *\n */g, '\n');
  return keepEnds ? lines.replace(/^\n+|\n+$/g, '') : lines.trim();
}

/**
 * Reads tab-separated text (Excel's text/plain): a field that starts with a quote runs to the closing quote ("" = a quote,
 * line breaks stay inside); the final line break ends the last row.
 * @param {string} text
 * @returns {string[][]}
 */
function parseTsv(text) {
  /** @type {string[][]} */
  const rows = [];
  let row = [];
  let i = 0;
  const n = text.length;
  while (i < n) {
    let field = '';
    if (text[i] === '"') {
      i++;
      for (;;) {
        const q = text.indexOf('"', i);
        if (q < 0) {
          field += text.slice(i);
          i = n;
          break;
        }
        field += text.slice(i, q);
        if (text[q + 1] === '"') {
          field += '"';
          i = q + 2;
        } else {
          i = q + 1;
          break;
        }
      }
      field = field.replace(/\r\n?/g, '\n');
      // Anything between the closing quote and the next tab / line break is kept as it is.
      while (i < n && text[i] !== '\t' && text[i] !== '\n' && text[i] !== '\r') field += text[i++];
    } else {
      let j = i;
      while (j < n && text[j] !== '\t' && text[j] !== '\n' && text[j] !== '\r') j++;
      field = text.slice(i, j);
      i = j;
    }
    row.push(field);
    if (i >= n) break;
    if (text[i] === '\t') {
      i++;
      if (i >= n) row.push('');
    } else {
      if (text[i] === '\r' && text[i + 1] === '\n') i++;
      i++;
      rows.push(row);
      row = [];
    }
  }
  if (row.length > 0) rows.push(row);
  return rows;
}

/**
 * Sends a pasted block: at the top-left of the selection, or into every cell of the selection when one cell was copied.
 * @param {SheetView} view @param {string[][]} table
 */
function pasteTable(view, table) {
  const sheetId = view.meta.id;
  const last = view.sel.ranges[view.sel.ranges.length - 1];
  if (sheetId === undefined || !last) return;
  const rows = table.length;
  const cols = table.reduce((m, row) => Math.max(m, row.length), 0);
  /** @type {[r: number, c: number, text: string][]} */
  const cells = [];
  /** @type {Range | null} */
  let block = null;
  if (rows === 1 && cols === 1 && rangesCellCount(view.sel.ranges) > 1) {
    if (rangesCellCount(view.sel.ranges) > EDIT_MAX_CELLS) return tooLarge();
    for (const rg of view.sel.ranges) for (let r = rg.r0; r <= rg.r1; r++) for (let c = rg.c0; c <= rg.c1; c++) cells.push([r, c, table[0][0]]);
  } else {
    if (rows * cols > EDIT_MAX_CELLS) return tooLarge();
    if (last.r0 + rows > view.maxR || last.c0 + cols > view.maxC) {
      setStatusMessage('This does not fit: it would go past the end of the sheet.', 'warn');
      return;
    }
    for (let i = 0; i < rows; i++) for (let j = 0; j < table[i].length; j++) cells.push([last.r0 + i, last.c0 + j, table[i][j]]);
    block = { r0: last.r0, c0: last.c0, r1: last.r0 + rows - 1, c1: last.c0 + cols - 1 };
  }
  if (cells.length === 0) return;
  if (cells.length <= OVERLAY_MAX_CELLS) for (const [r, c, text] of cells) setCellOverlay(view.index, r, c, text);
  scheduleRender();
  updateFormulaBar();
  sendEdit({ kind: 'setCells', sheetId, cells });
  if (block && (rows > 1 || cols > 1)) selectRange(view, block);

  function tooLarge() {
    setStatusMessage('This change is too large (max 1,000,000 cells).', 'warn');
  }
}

// ----- STRUCTURE MENUS -----
// The row / column / cell context menu (contract §10; built for CSV in P3, reused by P4): insert and delete rows and
// columns, clear contents, sort. It offers only the kinds in editState.kinds; the host still checks every edit and may
// refuse it (for example column edits in a file split on spaces). One menu action = one `edit` = one undo step.
// (0.2.2 S5) xlsx: the same menu once the host offers the P4 kinds (xlsxToolsOn), plus xlsx-only items: Clear formats,
// Clear all, Merge / Unmerge cells, Filter… / Clear filter, Auto-fit row height / column width.

/** The live status text of a finished structure edit. @type {Partial<Record<EditKind, true>>} */
const STRUCTURE_DONE = { insertRows: true, deleteRows: true, insertCols: true, deleteCols: true, sort: true };

/** @param {EditKind} kind Does the host offer this kind now? */
function hasEditKind(kind) {
  const s = G?.editState;
  return !!s && s.editable && !!s.kinds && s.kinds.includes(kind);
}

/** @param {number} n @param {string} word @returns {string} "1 row", "3 rows" */
function countOf(n, word) {
  return n === 1 ? `1 ${word}` : `${formatCount(n)} ${word}s`;
}

/** @param {EditIntent} it @returns {string} */
function structureDoneText(it) {
  switch (it.kind) {
    case 'insertRows':
      return `Inserted ${countOf(it.count, 'row')}.`;
    case 'deleteRows':
      return `Deleted ${countOf(it.count, 'row')}.`;
    case 'insertCols':
      return `Inserted ${countOf(it.count, 'column')}.`;
    case 'deleteCols':
      return `Deleted ${countOf(it.count, 'column')}.`;
    case 'sort':
      return `Sorted by column ${colName(it.key)}, ${it.desc ? 'Z to A' : 'A to Z'}. Row 1 stays on top.`;
    default:
      return 'Done.';
  }
}

/**
 * The menu items for a click on a row header, a column header or a cell. Groups are separated by `null`.
 * Counts follow the last selected range; a range past the used area changes nothing there, so its items are disabled.
 * @param {SheetView} view @param {'row' | 'col' | 'cell'} scope
 * @returns {(UiMenuItem | null)[]}
 */
function structureEntries(view, scope) {
  const rng = view.sel.ranges[view.sel.ranges.length - 1];
  const sheetId = view.meta.id;
  if (!rng || sheetId === undefined) return [];
  const nRows = view.meta.rowCount;
  const nCols = view.meta.colCount;
  const rows = Math.min(rng.r1, nRows - 1) - rng.r0 + 1;
  const cols = Math.min(rng.c1, nCols - 1) - rng.c0 + 1;
  const spaceCols = G?.delimited?.delimiter === ' ';
  const noSpace = 'Not available: this file is split on runs of spaces, so a column cannot be inserted or deleted safely.';
  /** @type {(UiMenuItem | null)[]} */
  const out = [];
  /** @param {(UiMenuItem | null)[]} group */
  const addGroup = (group) => {
    if (group.length === 0) return;
    if (out.length > 0) out.push(null);
    out.push(...group);
  };
  /** @param {EditIntent} intent @returns {() => void} */
  const run = (intent) => () => runStructureEdit(intent);
  if (scope !== 'col') {
    /** @type {UiMenuItem[]} */
    const g = [];
    const n = Math.max(1, rows);
    if (hasEditKind('insertRows')) {
      g.push({ icon: TOOL_ICONS.rowAdd, label: `Insert ${countOf(n, 'row')} above`, disabled: rows < 1, run: run({ kind: 'insertRows', sheetId, at: rng.r0, count: n }) });
      g.push({
        icon: TOOL_ICONS.rowAddBelow,
        label: `Insert ${countOf(n, 'row')} below`,
        disabled: rows < 1 || rng.r0 + rows >= nRows,
        title: rng.r0 + rows >= nRows ? 'This is the last row: type in the row below it to add rows at the end.' : undefined,
        run: run({ kind: 'insertRows', sheetId, at: rng.r0 + rows, count: n }),
      });
    }
    addGroup(g);
  }
  if (scope !== 'row') {
    /** @type {UiMenuItem[]} */
    const g = [];
    const n = Math.max(1, cols);
    if (hasEditKind('insertCols')) {
      g.push({ icon: TOOL_ICONS.colAdd, label: `Insert ${countOf(n, 'column')} left`, disabled: cols < 1 || spaceCols, title: spaceCols ? noSpace : undefined, run: run({ kind: 'insertCols', sheetId, at: rng.c0, count: n }) });
      g.push({
        icon: TOOL_ICONS.colAddRight,
        label: `Insert ${countOf(n, 'column')} right`,
        disabled: cols < 1 || spaceCols || rng.c0 + cols >= nCols,
        title: spaceCols ? noSpace : rng.c0 + cols >= nCols ? 'This is the last column: type in the column next to it to add columns at the end.' : undefined,
        run: run({ kind: 'insertCols', sheetId, at: rng.c0 + cols, count: n }),
      });
    }
    addGroup(g);
  }
  /** @type {UiMenuItem[]} */
  const del = [];
  if (scope !== 'col' && hasEditKind('deleteRows')) del.push({ icon: TOOL_ICONS.rowDel, label: `Delete ${countOf(Math.max(1, rows), 'row')}`, disabled: rows < 1, run: run({ kind: 'deleteRows', sheetId, at: rng.r0, count: Math.max(1, rows) }) });
  if (scope !== 'row' && hasEditKind('deleteCols')) {
    del.push({ icon: TOOL_ICONS.colDel, label: `Delete ${countOf(Math.max(1, cols), 'column')}`, disabled: cols < 1 || spaceCols, title: spaceCols ? noSpace : undefined, run: run({ kind: 'deleteCols', sheetId, at: rng.c0, count: Math.max(1, cols) }) });
  }
  addGroup(del);
  const xlsx = xlsxMenuEntries(view, scope);
  addGroup([...(canClear() ? [{ icon: TOOL_ICONS.clear, label: 'Clear contents', hint: 'Delete', run: () => runClear() }] : []), ...xlsx.clear]);
  addGroup(xlsx.merge);
  addGroup(xlsx.size);
  /** @type {UiMenuItem[]} */
  const order = [];
  if (scope !== 'row' && hasEditKind('sort')) {
    const key = view.sel.active.c;
    const sortRange = { r0: 0, c0: 0, r1: Math.max(0, nRows - 1), c1: Math.max(0, nCols - 1) };
    const dis = key >= nCols || nRows < 3;
    const title = 'Sorts all rows by this column. Row 1 is the header and stays on top.';
    order.push(
      { icon: TOOL_ICONS.sortUp, label: 'Sort A to Z', hint: `column ${colName(key)}`, disabled: dis, title, run: run({ kind: 'sort', sheetId, range: sortRange, key, desc: false, header: true }) },
      { icon: TOOL_ICONS.sortDown, label: 'Sort Z to A', hint: `column ${colName(key)}`, disabled: dis, title, run: run({ kind: 'sort', sheetId, range: sortRange, key, desc: true, header: true }) },
    );
  }
  addGroup([...order, ...xlsx.filter]);
  return out;
}

/**
 * (0.2.2) The xlsx-only items of the row / column / cell menu, each only while the host offers its kind.
 * @param {SheetView} view @param {'row' | 'col' | 'cell'} scope @returns {Record<'clear' | 'merge' | 'size' | 'filter', UiMenuItem[]>}  by menu group
 */
function xlsxMenuEntries(view, scope) {
  const sheetId = view.meta.id;
  /** @type {ReturnType<typeof xlsxMenuEntries>} */
  const out = { clear: [], merge: [], size: [], filter: [] };
  if (sheetId === undefined || !xlsxToolsOn()) return out;
  if (hasEditKind('clear')) {
    out.clear.push({ icon: TOOL_ICONS.clearFormat, label: 'Clear formats', run: () => runClearFormats(view, 'formats') });
    out.clear.push({ icon: TOOL_ICONS.clearAll, label: 'Clear all', title: 'Clears the contents and the formats.', run: () => runClearFormats(view, 'all') });
  }
  const rg = view.sel.ranges[view.sel.ranges.length - 1];
  if (scope === 'cell' && hasEditKind('merge')) {
    const why = mergeProblem(view);
    out.merge.push({ icon: TOOL_ICONS.merge, label: 'Merge cells', disabled: !!why, title: why || undefined, run: () => runMerge(view) });
  }
  if (hasEditKind('unmerge') && selectionMerge(view) >= 0) {
    const many = view.sel.ranges.length > 1;
    out.merge.push({ icon: TOOL_ICONS.unmerge, label: 'Unmerge cells', disabled: many, title: many ? UNMERGE_ONE_RANGE_TEXT : undefined, run: () => runUnmerge(view) });
  }
  if (hasEditKind('resize') && rg) {
    // The lines of the last range within the used area; null when more than one resize may change.
    /** @param {number} a @param {number} b @returns {number[] | null} */
    const lines = (a, b) => (b - a >= RESIZE_MAX_LINES ? null : Array.from({ length: Math.max(0, b - a + 1) }, (_, k) => a + k));
    const rows = lines(rg.r0, Math.min(rg.r1, view.meta.rowCount - 1));
    const cols = lines(rg.c0, Math.min(rg.c1, view.meta.colCount - 1));
    /** @param {'row' | 'col'} axis @param {number[] | null} list @returns {UiMenuItem[]} */
    const items = (axis, list) => {
      const name = axis === 'col' ? 'column' : 'row';
      const off = !list || !list.length;
      const title = list ? undefined : `Select at most ${formatCount(RESIZE_MAX_LINES)} ${name}s.`;
      return [
        { icon: axis === 'col' ? TOOL_ICONS.width : TOOL_ICONS.height, label: axis === 'col' ? 'Column width…' : 'Row height…', disabled: off, title, run: () => list && openSizeDialog(view, axis, list) },
        { icon: axis === 'col' ? TOOL_ICONS.fitWidth : TOOL_ICONS.fitHeight, label: `Auto-fit ${name} ${axis === 'col' ? 'width' : 'height'}`, disabled: off, title, run: () => list && autoFit(view, axis, list) },
      ];
    };
    if (scope !== 'col') out.size.push(...items('row', rows));
    if (scope !== 'row') out.size.push(...items('col', cols));
  }
  if (scope !== 'row' && canFilter()) {
    const c = view.sel.active.c;
    out.filter.push({ icon: TOOL_ICONS.filter, label: 'Filter…', hint: 'Alt+Down', run: () => openFilter(view, c) });
    if (columnFilter(view, c)) out.filter.push({ icon: TOOL_ICONS.filterOff, label: 'Clear filter', hint: `column ${colName(c)}`, run: () => clearFilter(view, c) });
  }
  return out;
}

/** The menu's Clear contents (the same edit as the Delete key). */
function runClear() {
  closeMenu();
  G?.dom.scroller.focus({ preventScroll: true });
  clearSelectionContents(activeView());
}

/** The menu's Clear formats / Clear all, one edit for all ranges of the selection. @param {SheetView} view @param {'formats' | 'all'} what */
function runClearFormats(view, what) {
  if (view.meta.id === undefined) return;
  if (view.sel.ranges.length > 1000) {
    closeMenu();
    setStatusMessage('This change is too large (max 1,000 ranges).', 'warn');
    return;
  }
  runStructureEdit({ kind: 'clear', sheetId: view.meta.id, ranges: view.sel.ranges.map((rg) => ({ r0: rg.r0, c0: rg.c0, r1: rg.r1, c1: rg.c1 })), what });
}

/** Sends a structure edit; the focus goes back to the grid. @param {EditIntent} intent */
function runStructureEdit(intent) {
  closeMenu();
  G?.dom.scroller.focus({ preventScroll: true });
  sendEdit(intent);
}

/** Time of the last context-menu key: the browser's own `contextmenu` event that follows it is ignored. */
let ctxKeyAt = 0;

/** @param {MouseEvent} e */
function onGridContextMenu(e) {
  const g = G;
  // An xlsx grid keeps VS Code's own menu (Cut / Copy / Paste) until the host offers the P4 kinds (0.2.2, dark launch).
  if (!g || g.sheet < 0 || (g.kind !== 'csv' && !xlsxToolsOn())) return;
  if (Date.now() - ctxKeyAt < 500) {
    e.preventDefault();
    return;
  }
  const sc = g.dom.scroller;
  const rect = sc.getBoundingClientRect();
  const vx = scrollerX(rect, e.clientX);
  const vy = e.clientY - rect.top;
  if (vx >= sc.clientWidth || vy >= sc.clientHeight || vx < 0 || vy < 0) return; // scrollbars keep VS Code's menu
  const view = activeView();
  if (!view.L) return;
  const hit = hitTest(vx, vy);
  if (hit.area === 'corner' || g.cellBox) return;
  /** @type {'row' | 'col' | 'cell'} */
  const scope = hit.area === 'rowhdr' ? 'row' : hit.area === 'colhdr' ? 'col' : 'cell';
  if (structureEntries(view, scope).length === 0) return; // nothing to offer: VS Code's own menu, and the selection stays
  // A right click inside the selection keeps it (the menu acts on it); else it selects the cell / row / column first.
  // On a header: only whole rows / columns count, and only the last range, the one the menu inserts at and deletes.
  const last = view.sel.ranges[view.sel.ranges.length - 1];
  if (scope === 'cell') {
    if (!selectionContains(view, hit.r, hit.c)) selectCell(view, hit.r, hit.c);
  } else if (scope === 'row') {
    if (!last || !isFullRows(view, last) || hit.r < last.r0 || hit.r > last.r1) selectLines(view, 'rows', hit.r, hit.r, false);
  } else if (!last || !isFullCols(view, last) || hit.c < last.c0 || hit.c > last.c1) selectLines(view, 'cols', hit.c, hit.c, false);
  if (!openStructureMenu(view, scope, e.clientX, e.clientY)) return; // nothing to offer: VS Code's own menu
  e.preventDefault();
  e.stopPropagation();
}

/**
 * The keyboard twin of the right click (the Menu key, Shift+F10): opens the menu next to the active cell.
 * @param {SheetView} view
 * @returns {boolean} false when the menu has nothing to offer
 */
function openContextMenuAtActive(view) {
  const g = G;
  if (!g || (g.kind !== 'csv' && !xlsxToolsOn()) || !view.L) return false;
  const a = view.sel.active;
  scrollCellIntoView(view, a.r, a.c);
  const L = /** @type {Layout} */ (view.L);
  const sc = g.dom.scroller;
  const rect = sc.getBoundingClientRect();
  const area = cellArea(view, a.r, a.c);
  const dx = area.c0 >= L.fc ? sc.scrollLeft : 0;
  const dy = area.r0 >= L.fr ? virtualScrollTop() : 0;
  const x = clamp(L.hdrW + L.colLeft[area.c0] - dx + 8, 0, sc.clientWidth);
  const y = clamp(L.hdrH + L.rowTop[area.r0] - dy + 8, 0, sc.clientHeight);
  const opened = openStructureMenu(view, 'cell', L.rtl ? rect.right - x : rect.left + x, rect.top + y);
  // only a menu that opened makes the browser's follow-up `contextmenu` event ours to swallow
  ctxKeyAt = opened ? Date.now() : 0;
  return opened;
}

/**
 * Builds and shows the menu at a viewport point; the first enabled item takes the focus.
 * @param {SheetView} view @param {'row' | 'col' | 'cell'} scope @param {number} x @param {number} y
 * @returns {boolean} false when the menu is empty
 */
function openStructureMenu(view, scope, x, y) {
  const g = G;
  if (!g) return false;
  const entries = structureEntries(view, scope);
  if (entries.length === 0) return false;
  const label = scope === 'row' ? 'Row' : scope === 'col' ? 'Column' : 'Cell';
  showMenu(entries, { label: `${label} menu`, cls: 'fv-ctx', x, y });
  return true;
}

// ----- FIND BAR -----
// Find & Replace for delimited text (contract §8.4, §10). Ctrl+F opens it, Ctrl+H opens it with the Replace row; F3 /
// Shift+F3 and Enter / Shift+Enter go to the next / previous match, Esc closes it. The host searches the values (never
// the file text): `find` answers with the matches (`all`, for the count) or one match (`next` / `prev`, from the active
// cell). Replace changes the active cell if it matches (one `setCells`), then moves on; Replace All is ONE `replaceAll`
// edit (one undo step) that the host plans over every value.
// (0.2.2 S5) xlsx: the same bar, with two more options shown only for xlsx: Search formulas (lookIn) and Search all
// sheets (scope); a match on another sheet opens that sheet. Offered only with the P4 kinds (xlsxToolsOn, dark launch).

/** Options kept while the view is open (also when the bar is closed and opened again). */
const findOpts = { text: '', replace: '', matchCase: false, wholeCell: false, regex: false, formulas: false, workbook: false };

/**
 * @typedef {object} FindUi
 * @property {HTMLElement} el  the bar
 * @property {HTMLInputElement} find
 * @property {HTMLInputElement} replace
 * @property {HTMLElement} replaceRow
 * @property {HTMLButtonElement} toggle  shows / hides the Replace row
 * @property {HTMLElement} count
 * @property {HTMLButtonElement} caseBtn
 * @property {HTMLButtonElement} wholeBtn
 * @property {HTMLButtonElement} regexBtn
 * @property {HTMLButtonElement} formulasBtn  xlsx: search the formulas instead of the values
 * @property {HTMLButtonElement} workbookBtn  xlsx: search every sheet
 * @property {HTMLButtonElement} replaceBtn
 * @property {HTMLButtonElement} replaceAllBtn
 * @property {boolean} replaceOpen
 * @property {number} seq  last request id
 * @property {number} allSeq  id of the last 'all' request (older answers are dropped)
 * @property {boolean} [stale]  the count is for an older Find text: an 'all' request is scheduled or not answered yet
 * @property {number} [replaceAfterFind]  id of the 'all' request whose answer Replace all waits for (0 = none)
 * @property {number} navSeq  id of the last next / prev request
 * @property {ReturnType<typeof setTimeout> | undefined} timer
 * @property {{ r: number, c: number, sheetId: SheetId }[]} all  matches of the last 'all' answer (row-major)
 * @property {number} total  cells that match (all of them, even when `all` is cut)
 * @property {string} allQuery  the query of the last 'all' request (JSON)
 * @property {string} listQuery  the query `all` and `total` belong to (JSON)
 * @property {boolean} counting  xlsx: a next / prev match came first; the count of this query is still on its way
 * @property {boolean} truncated
 * @property {string} error  the host's message about the pattern / a stopped search, '' when fine
 * @property {{ editId: number, total: number } | null} replacing  the Replace All in flight
 */

/** @type {FindUi | null} */
let findUi = null;

/** @returns {boolean} Is Find available in this view? (delimited text; xlsx once the host offers the P4 kinds) */
function canFind() {
  return !!G && G.sheet >= 0 && (G.kind === 'csv' || xlsxToolsOn());
}

/**
 * Opens the bar (or moves the focus into it).
 * @param {boolean} withReplace  Ctrl+H: show the Replace row
 * @returns {boolean} false when this view has no Find
 */
function openFindBar(withReplace) {
  const g = G;
  if (!g || !canFind()) return false;
  closeMenu();
  const ui = findUi ?? buildFindBar();
  findUi = ui;
  const host = g.dom.scroller.parentElement;
  if (!host) return false;
  if (!ui.el.isConnected) host.appendChild(ui.el);
  ui.el.hidden = false;
  g.dom.findBtn.setAttribute('aria-expanded', 'true');
  ui.el.dir = isRtl() ? 'rtl' : 'ltr';
  if (withReplace) ui.replaceOpen = true;
  updateFindBar();
  // Ctrl+H with a search already typed: the next keys are the replacement (as in VS Code)
  const box = withReplace && ui.find.value !== '' && !ui.replaceRow.hidden && !ui.replace.disabled ? ui.replace : ui.find;
  box.focus({ preventScroll: true });
  box.select();
  if (ui.find.value !== '') scheduleFind(0);
  return true;
}

/** Hides the bar; the focus goes back to the grid. */
function closeFindBar() {
  const ui = findUi;
  if (!ui || ui.el.hidden) return;
  ui.el.hidden = true;
  G?.dom.findBtn.setAttribute('aria-expanded', 'false');
  ui.seq++;
  ui.allSeq = ui.seq;
  ui.navSeq = ui.seq;
  findNavAt = 0; // a pending next / prev answer is dropped now: Replace must not wait for it
  ui.replaceAfterFind = 0;
  clearTimeout(ui.timer);
  G?.dom.scroller.focus({ preventScroll: true });
}

function disposeFindBar() {
  if (!findUi) return;
  clearTimeout(findUi.timer);
  findUi.el.remove();
  findUi = null;
}

/** @returns {FindUi} */
function buildFindBar() {
  /** @param {string} label @param {string | Node} text @param {string} title @param {() => void} onclick */
  const button = (label, text, title, onclick) => /** @type {HTMLButtonElement} */ (h('button', { class: typeof text === 'string' ? 'fv-find-btn fv-btn fv-btn-secondary' : 'fv-find-btn fv-icon-btn', type: 'button', 'aria-label': label, title, onclick }, text));
  /** @param {string} label @param {string} text @param {string} title @param {'matchCase' | 'wholeCell' | 'regex' | 'formulas' | 'workbook'} opt */
  const toggleBtn = (label, text, title, opt) => {
    const b = /** @type {HTMLButtonElement} */ (h('button', { class: 'fv-find-btn fv-icon-btn fv-find-opt', type: 'button', 'aria-label': label, 'aria-pressed': String(findOpts[opt]), title }, text));
    b.addEventListener('click', (ev) => {
      findOpts[opt] = !findOpts[opt];
      b.setAttribute('aria-pressed', String(findOpts[opt]));
      scheduleFind(0);
      if (ev.detail > 0) find.focus({ preventScroll: true }); // a mouse click; from the keyboard the focus stays, so the new state is announced
    });
    return b;
  };
  const find = /** @type {HTMLInputElement} */ (
    h('input', { class: 'fv-find-input fv-field', type: 'text', spellcheck: 'false', autocomplete: 'off', maxlength: '1000', 'aria-label': 'Find', placeholder: 'Find', value: findOpts.text })
  );
  const replace = /** @type {HTMLInputElement} */ (
    h('input', { class: 'fv-find-input fv-field', type: 'text', spellcheck: 'false', autocomplete: 'off', maxlength: '1000', 'aria-label': 'Replace with', placeholder: 'Replace', value: findOpts.replace })
  );
  const count = h('span', { class: 'fv-find-count', role: 'status', 'aria-live': 'polite' });
  const toggle = /** @type {HTMLButtonElement} */ (
    h('button', { class: 'fv-find-btn fv-icon-btn fv-find-toggle', type: 'button', 'aria-label': 'Show Replace', 'aria-expanded': 'false', title: 'Show Replace (Ctrl+H)', onclick: () => toggleReplaceRow() }, icon(ICONS.chevronRight))
  );
  const caseBtn = toggleBtn('Match case', 'Aa', 'Match case (Alt+C)', 'matchCase');
  const wholeBtn = toggleBtn('Match the whole cell', 'Cell', 'Match the whole cell (Alt+W)', 'wholeCell');
  const regexBtn = toggleBtn('Use regular expression', '.*', 'Use regular expression (Alt+R)', 'regex');
  const formulasBtn = toggleBtn('Search formulas', 'fx', 'Search formulas instead of values (Alt+L)', 'formulas');
  const workbookBtn = toggleBtn('Search all sheets', 'All', 'Search all sheets (Alt+B)', 'workbook');
  formulasBtn.hidden = true;
  workbookBtn.hidden = true;
  const replaceBtn = button('Replace', 'Replace', 'Replace this cell, then go to the next match (Enter)', () => findReplaceOne());
  const replaceAllBtn = button('Replace all', 'Replace all', 'Replace in every matching cell: one undo step (Ctrl+Alt+Enter)', () => findReplaceAll());
  const replaceRow = h('div', { class: 'fv-find-row fv-find-replace', hidden: true }, replace, replaceBtn, replaceAllBtn);
  const el = h(
    'div',
    { class: 'fv-find fv-float', role: 'search', 'aria-label': 'Find and replace', hidden: true },
    h(
      'div',
      { class: 'fv-find-row' },
      toggle,
      find,
      caseBtn,
      wholeBtn,
      regexBtn,
      formulasBtn,
      workbookBtn,
      count,
      button('Previous match', icon(ICONS.chevronUp), 'Previous match (Shift+Enter)', () => findStep('prev')),
      button('Next match', icon(ICONS.chevronDown), 'Next match (Enter)', () => findStep('next')),
      button('Close', icon(ICONS.close), 'Close (Escape)', () => closeFindBar()),
    ),
    replaceRow,
  );
  /** @type {FindUi} */
  const ui = { el, find, replace, replaceRow, toggle, count, caseBtn, wholeBtn, regexBtn, formulasBtn, workbookBtn, replaceBtn, replaceAllBtn, replaceOpen: false, seq: 0, allSeq: 0, navSeq: 0, timer: undefined, all: [], total: 0, allQuery: '', listQuery: '', counting: false, truncated: false, error: '', replacing: null };
  find.addEventListener('input', () => {
    findOpts.text = find.value;
    scheduleFind(150);
  });
  replace.addEventListener('input', () => {
    findOpts.replace = replace.value;
  });
  el.addEventListener('keydown', onFindKeyDown);
  return ui;
}

/** @param {KeyboardEvent} e */
function onFindKeyDown(e) {
  const ui = findUi;
  if (!ui || e.isComposing) return;
  const ctrl = e.ctrlKey || e.metaKey;
  const key = e.key.toLowerCase();
  // Typing in the boxes is undone by the browser, not by the document: the keys do not reach VS Code (D-026).
  if (ctrl && !e.altKey && (key === 'z' || key === 'y')) {
    e.stopPropagation();
    return;
  }
  // Alt+C / W / R by physical key: on macOS Option+C types another character, so `key` is not 'c'
  const altLetter = e.altKey && !ctrl && !e.shiftKey ? (e.code === 'KeyC' ? 'c' : e.code === 'KeyW' ? 'w' : e.code === 'KeyR' ? 'r' : e.code === 'KeyL' ? 'l' : e.code === 'KeyB' ? 'b' : key) : '';
  // Enter belongs to the two boxes only: on a button it must keep its own click (Close, Replace all, the options)
  const inBox = e.target === ui.find || e.target === ui.replace;
  if (e.key === 'Escape') closeFindBar();
  else if (e.key === 'Enter' && ctrl && e.altKey) findReplaceAll();
  else if (e.key === 'Enter' && !ctrl && !e.altKey && inBox && e.target === ui.replace) findReplaceOne();
  else if (e.key === 'Enter' && !ctrl && !e.altKey && inBox) findStep(e.shiftKey ? 'prev' : 'next');
  else if (altLetter === 'c' || altLetter === 'w' || altLetter === 'r') (altLetter === 'c' ? ui.caseBtn : altLetter === 'w' ? ui.wholeBtn : ui.regexBtn).click();
  else if ((altLetter === 'l' || altLetter === 'b') && G?.kind === 'sheet') (altLetter === 'l' ? ui.formulasBtn : ui.workbookBtn).click();
  else return;
  e.preventDefault();
  e.stopPropagation();
}

function toggleReplaceRow() {
  const ui = findUi;
  if (!ui) return;
  ui.replaceOpen = !ui.replaceOpen;
  updateFindBar();
  (ui.replaceOpen ? ui.replace : ui.find).focus({ preventScroll: true });
}

/** Shows what the host allows: the Replace row and buttons follow editState. */
function updateFindBar() {
  const ui = findUi;
  if (!ui) return;
  const canReplace = hasEditKind('replaceAll') || hasEditKind('setCells');
  const open = ui.replaceOpen && canReplace;
  ui.formulasBtn.hidden = G?.kind !== 'sheet';
  ui.workbookBtn.hidden = G?.kind !== 'sheet';
  ui.find.title = G?.kind === 'sheet' ? '* finds any characters, ? finds one character; type ~* or ~? to find * or ? itself' : '';
  ui.replaceRow.hidden = !open;
  ui.toggle.hidden = !canReplace;
  ui.toggle.replaceChildren(icon(open ? ICONS.chevronDown : ICONS.chevronRight));
  ui.toggle.setAttribute('aria-expanded', String(open));
  ui.toggle.setAttribute('aria-label', open ? 'Hide Replace' : 'Show Replace');
  ui.toggle.title = open ? 'Hide Replace' : 'Show Replace (Ctrl+H)';
  ui.replaceBtn.disabled = !(hasEditKind('setCells') && isCellEditable());
  ui.replaceAllBtn.disabled = !hasEditKind('replaceAll');
  ui.replace.disabled = !canReplace;
  // focus inside a part that was just hidden or disabled would fall to the page: move it to the Find box
  const ae = document.activeElement;
  if (ae instanceof HTMLElement && ui.el.contains(ae) && ae !== ui.find && (ae.closest('[hidden]') || /** @type {HTMLButtonElement} */ (ae).disabled)) ui.find.focus({ preventScroll: true });
}

/** @returns {FindQuery} */
function currentFindQuery() {
  const xlsx = G?.kind === 'sheet';
  const scope = !xlsx ? 'csv' : findOpts.workbook ? 'workbook' : (activeView().meta.id ?? 'workbook');
  return { scope, text: findOpts.text, matchCase: findOpts.matchCase, regex: findOpts.regex, wholeCell: findOpts.wholeCell, lookIn: xlsx && findOpts.formulas ? 'formulas' : 'values' };
}

/** @returns {SheetId} the sheet id a Find match / request is about ('csv' for delimited text) */
function findSheetId() {
  return G?.kind === 'sheet' ? (activeView().meta.id ?? '') : 'csv';
}

/** Looks again for the matches shortly (typing, an option changed). @param {number} delay */
function scheduleFind(delay) {
  const ui = findUi;
  if (!ui) return;
  clearTimeout(ui.timer);
  ui.stale = true;
  ui.replaceAfterFind = 0; // a waiting Replace all was for the previous text or options
  ui.timer = setTimeout(requestAll, delay);
}

/** The data changed (an edit, undo, another panel): the match list is out of date. */
function findDataChanged() {
  if (findUi && !findUi.el.hidden && findOpts.text !== '') scheduleFind(150);
}

function requestAll() {
  const ui = findUi;
  if (!ui || !G || !canFind()) return;
  ui.timer = undefined; // fired, or replaced by this request
  if (findOpts.text === '') {
    ui.seq++;
    ui.allSeq = ui.seq;
    ui.all = [];
    ui.total = 0;
    ui.truncated = false;
    ui.error = '';
    ui.stale = false;
    ui.counting = false;
    updateFindCount();
    return;
  }
  ui.allSeq = ++ui.seq;
  const query = currentFindQuery();
  ui.allQuery = JSON.stringify(query);
  post({ type: 'find', reqId: ui.allSeq, query, direction: 'all' });
}

/**
 * Goes to the next / previous match after the active cell (wraps around). The answer arrives as `findResult`.
 * @param {'next' | 'prev'} direction
 * @returns {boolean} false when there is nothing to do (no Find here)
 */
function findStep(direction) {
  if (!G || !canFind()) return false;
  // F3 with the bar closed shows it (so the text being searched is visible) and goes on from the active cell.
  if (!findUi || findUi.el.hidden) {
    if (!openFindBar(false)) return false;
    if (findOpts.text !== '') scheduleFind(0);
  }
  const ui = /** @type {FindUi} */ (findUi);
  if (findOpts.text === '') {
    ui.find.focus({ preventScroll: true });
    return true;
  }
  const a = activeView().sel.active;
  ui.navSeq = ++ui.seq;
  findNavAt = Date.now();
  post({ type: 'find', reqId: ui.navSeq, query: currentFindQuery(), from: { sheetId: findSheetId(), r: a.r, c: a.c }, direction });
  return true;
}

/** The match to name in the status, `name`: its sheet ('' = not needed). Its rows may still be on their way (onRows). @type {{ sheet: number, r: number, c: number, name: string } | null} */
let foundCell = null;

/** The focus stays in the Find box, so the grid does not announce the match: the status says it (again with the text once the rows are here). */
function sayFound() {
  const f = foundCell;
  if (!f || !G) return;
  const a = G.sheet === f.sheet ? activeView().sel.active : null;
  if (!a || a.r !== f.r || a.c !== f.c) {
    foundCell = null;
    return;
  }
  if (getRow(f.sheet, f.r) !== undefined) foundCell = null;
  const shown = displayText(cellAt(activeView(), f.r, f.c));
  setStatusMessage(`${f.name ? `${f.name}, ` : ''}${colName(f.c)}${f.r + 1}${shown ? ': ' + shown.slice(0, 60) : ''}`, 'info');
}

/** When the last next / prev request was sent (0 = answered): Replace waits for the answer, else it would replace the same cell twice. */
let findNavAt = 0;

/** @param {FindResultMessage} msg */
function onFindResult(msg) {
  const ui = findUi;
  if (!ui || !G || !canFind()) return;
  if (msg.reqId === ui.allSeq) {
    ui.all = msg.matches.map((m) => ({ r: m.r, c: m.c, sheetId: m.sheetId }));
    ui.total = msg.total;
    ui.listQuery = ui.allQuery;
    ui.counting = false;
    ui.truncated = msg.truncated;
    ui.error = msg.error ?? '';
    if (ui.timer === undefined) ui.stale = false; // else a newer search is still waiting to be sent
    updateFindCount();
    if (ui.replaceAfterFind === msg.reqId) {
      ui.replaceAfterFind = 0;
      findReplaceAll();
    }
  } else if (msg.reqId === ui.navSeq) {
    findNavAt = 0;
    ui.error = msg.error ?? '';
    const m = msg.matches[0];
    if (!msg.totalUnknown) {
      if (m || !ui.error) ui.total = msg.total;
      ui.counting = false;
    } else if (ui.listQuery !== JSON.stringify(currentFindQuery())) {
      // the list is for another search; the count of this one comes with its 'all' answer
      ui.all = [];
      ui.total = 0;
      ui.counting = true;
    } else if (m && ui.total === 0) {
      ui.total = 1; // the count was stopped before this match
      ui.truncated = true;
    }
    // xlsx: a match on another sheet opens it (Search all sheets); Excel skips hidden sheets, so one is never opened
    const at = m && G.kind === 'sheet' ? sheetIndexById(m.sheetId) : -1;
    const onHidden = !!m && at >= 0 && G.meta.sheets[at].state !== 'visible' && !G.revealed.has(at);
    if (m && !onHidden) {
      if (at >= 0 && at !== G.sheet) activateSheet(at);
      const view = activeView();
      selectCell(view, m.r, m.c);
      scrollCellIntoView(view, m.r, m.c);
    }
    updateFindCount();
    if (ui.error) setStatusMessage(ui.error, 'warn');
    else if (onHidden) setStatusMessage('The match is on a hidden sheet. Unhide the sheet to see it.', 'info');
    else if (m) {
      const a = activeView().sel.active; // the top-left cell when the match is in a merged area
      foundCell = { sheet: G.sheet, r: a.r, c: a.c, name: G.kind === 'sheet' && findOpts.workbook ? activeView().meta.name : '' };
      sayFound(); // the count says "No results" itself
    }
  }
}

/** The "3 of 12" text (the position needs the full list: not when the host cut it). */
function updateFindCount() {
  const ui = findUi;
  if (!ui) return;
  let text = '';
  if (findOpts.text !== '') {
    if (ui.counting) text = 'Searching…';
    else if (ui.error && ui.total === 0) text = ui.truncated ? 'Stopped' : 'Invalid'; // a stopped search had a valid pattern
    else if (ui.total === 0) text = 'No results';
    else {
      const a = G && G.sheet >= 0 ? activeView().sel.active : null;
      const id = a ? findSheetId() : '';
      const at = a && !ui.truncated ? ui.all.findIndex((m) => m.r === a.r && m.c === a.c && (m.sheetId === id || G?.kind === 'csv')) : -1;
      const total = `${formatCount(ui.total)}${ui.truncated ? '+' : ''}`;
      text = at >= 0 ? `${formatCount(at + 1)} of ${total}` : `${total} found`;
    }
  }
  ui.count.textContent = text;
  ui.count.title = ui.error;
  ui.count.classList.toggle('fv-find-bad', ui.error !== '' && ui.total === 0);
}

/** @returns {boolean} xlsx: the search text has Excel's wildcards (* ? ~) */
function findHasWildcards() {
  return G?.kind === 'sheet' && !findOpts.regex && /[*?~]/.test(findOpts.text);
}

/**
 * Excel's wildcards as a regular expression source, the same rules as the host's xlsxFindPattern (src/renderers/sheet.ts).
 * @param {string} text @param {boolean} wholeCell @returns {string} '' when nothing is left to search
 */
function findWildcardSource(text, wholeCell) {
  const parts = [''];
  for (let i = 0; i < text.length; i++) {
    let ch = text[i];
    if (ch === '*') {
      parts.push('');
      continue;
    }
    const any = ch === '?';
    if (ch === '~') ch = text[++i] ?? '';
    parts[parts.length - 1] += any ? '[\\s\\S]' : ch.replace(/[.*+?^${}()|[\]\\/]/, '\\$&');
  }
  const openEnd = parts.length > 1 && parts[parts.length - 1] === '';
  const middle = parts.slice(1).filter((part) => part !== '');
  let source = parts[0];
  middle.forEach((part, k) => {
    source += wholeCell && !openEnd && k === middle.length - 1 ? `[\\s\\S]*${part}` : `(?=([\\s\\S]*?${part}))(?:\\${k + 1})`;
  });
  if (openEnd) source += source ? '[\\s\\S]*' : '[\\s\\S]+';
  return source;
}

/**
 * The expression for the current options, the same rules as the host's csvFindPattern / xlsxFindPattern (only used on ONE
 * cell value of a pattern the host has already accepted). @returns {RegExp | null}
 */
function findRegexLocal() {
  if (findOpts.text === '' || findUi?.error) return null;
  if (findHasWildcards()) {
    const wild = findWildcardSource(findOpts.text, findOpts.wholeCell);
    return wild ? new RegExp(findOpts.wholeCell ? `^(?:${wild})$` : wild, findOpts.matchCase ? 'g' : 'gi') : null;
  }
  let source = findOpts.regex ? findOpts.text : findOpts.text.replace(/[.*+?^${}()|[\]\\/]/g, '\\$&');
  if (findOpts.wholeCell) source = `^(?:${source})$`;
  try {
    return new RegExp(source, findOpts.matchCase ? 'gu' : 'giu');
  } catch {
    try {
      // unicode mode rejects escapes such as - @ and a literal '{' that VS Code's own Find accepts (same rule as the host)
      return findOpts.regex ? new RegExp(source, findOpts.matchCase ? 'g' : 'gi') : null;
    } catch {
      return null;
    }
  }
}

/** The longest value a regex with this many repeating parts (* + {n}) may run on; same numbers as the host (csvRegexCellLimit). @param {string} src */
function findRegexCellLimit(src) {
  let q = 0;
  for (let i = 0; i < src.length; i++) {
    const ch = src[i];
    if (ch === '\\') i++;
    else if (ch === '[') {
      i++;
      if (src[i] === '^') i++;
      if (src[i] === ']') i++;
      while (i < src.length && src[i] !== ']') i += src[i] === '\\' ? 2 : 1;
    } else if (ch === '*' || ch === '+' || (ch === '{' && /\d/.test(src[i + 1] ?? ''))) q++;
  }
  return q <= 1 ? 2000 : q === 2 ? 300 : q === 3 ? 100 : 40;
}

/** Replace: the active cell changes if it matches (like the host's Replace All: a plain replacement is as typed), then the next match is shown. */
function findReplaceOne() {
  const ui = findUi;
  const g = G;
  if (!ui || !g || !canFind() || !hasEditKind('setCells') || !isCellEditable()) return;
  if (findNavAt && Date.now() - findNavAt < 3000) return; // the move to the next match is still on its way
  const view = activeView();
  const a = view.sel.active;
  const sheetId = view.meta.id;
  const re = findRegexLocal();
  if (!re || sheetId === undefined) return;
  const cell = cellAt(view, a.r, a.c);
  // xlsx: a formula is replaced only when the search looks in formulas (its value is the formula's result)
  if (G?.kind === 'sheet' && cell?.f && !findOpts.formulas) {
    setStatusMessage('This cell has a formula: turn on Search formulas to replace in it.', 'info');
    findStep('next');
    return;
  }
  const value = cell ? rawValue(cell) : '';
  // the host bounds regex work by cell length (many * + in a row backtrack for ever on a long value): the same guard here
  if (value.length > (findOpts.regex ? findRegexCellLimit(findOpts.text) : findHasWildcards() && !findOpts.wholeCell ? 2000 : Infinity)) {
    setStatusMessage(`This value is too long for this ${findOpts.regex ? 'regular expression' : 'search pattern'}; it was not replaced.`, 'warn');
    return;
  }
  re.lastIndex = 0;
  if (value !== '' && re.test(value)) {
    re.lastIndex = 0;
    const rep = ui.replace.value;
    const next = findOpts.regex ? value.replace(re, rep) : value.replace(re, () => rep);
    if (next !== value) {
      setCellOverlay(view.index, a.r, a.c, next);
      scheduleRender();
      updateFormulaBar();
      sendEdit({ kind: 'setCells', sheetId, cells: [[a.r, a.c, next]] });
    }
  } else if (!cell && ui.total > 0) {
    setStatusMessage('The cell is still loading; press Replace again.', 'info');
    return;
  }
  findStep('next');
}

function findReplaceAll() {
  const ui = findUi;
  if (!ui || !canFind() || !hasEditKind('replaceAll')) return;
  if (findOpts.text === '') {
    ui.find.focus({ preventScroll: true });
    return;
  }
  if (ui.stale) {
    // the Find text changed a moment ago: count it first (the old count would decide and be announced)
    clearTimeout(ui.timer);
    ui.timer = undefined;
    requestAll();
    if (ui.stale) ui.replaceAfterFind = ui.allSeq;
    return;
  }
  if (ui.error && ui.total === 0) {
    setStatusMessage(ui.error, 'warn');
    return;
  }
  if (ui.total === 0) {
    setStatusMessage('Nothing to replace.', 'info');
    return;
  }
  const editId = nextEditId;
  sendEdit({ kind: 'replaceAll', query: currentFindQuery(), replace: ui.replace.value });
  if (nextEditId !== editId) ui.replacing = { editId, total: ui.total }; // only when an edit was really sent
}

/** @param {number} editId @param {number | undefined} replaced  the host's count (xlsx) @returns {string} the live status after a Replace All */
function replaceAllDoneText(editId, replaced) {
  const r = findUi?.replacing;
  if (findUi && r && r.editId === editId) {
    findUi.replacing = null;
    if (replaced === 0) return 'Nothing to replace.';
    return `Replaced in ${countOf(replaced ?? r.total, 'cell')}.`;
  }
  return 'Replaced.';
}

// ----- LINKS & NAVIGATION -----

/**
 * Internal link target (`#Sheet!A1`, `#'My Sheet'!A1:B2`, `Sheet2!B3`) or null for external links. Links into
 * another workbook (`other.xlsx#Sheet1!A1`, HYPERLINK's `[other.xlsx]Sheet1!A1`) are external: the host opens the file.
 * @param {string} href
 * @returns {{ sheet?: string, ref: string } | null}
 */
function parseInternalLink(href) {
  let s = href.trim();
  if (s.startsWith('#')) s = s.slice(1);
  else if (/^[a-z][a-z0-9+.-]*:/i.test(s) || s.includes('/') || s.includes('\\') || s.includes('#') || workbookLink(s)) return null;
  const bang = s.lastIndexOf('!');
  if (bang < 0) return /^\$?[A-Za-z]{1,3}\$?\d+(:\$?[A-Za-z]{1,3}\$?\d+)?$/.test(s) ? { ref: s } : href.startsWith('#') ? { ref: s } : null;
  let sheet = s.slice(0, bang);
  if (sheet.startsWith("'") && sheet.endsWith("'")) sheet = sheet.slice(1, -1).replace(/''/g, "'");
  return { sheet, ref: s.slice(bang + 1) };
}

/**
 * Excel's workbook reference in a HYPERLINK target, `[Book.xlsx]Sheet1!A1` or `'[Book.xlsx]My Sheet'!A1`, as the
 * file path and the location inside it (`Sheet1!A1`); null for anything else.
 * @param {string} s
 */
function workbookLink(s) {
  const m = /^'?\[([^\]]+)\](.*)$/.exec(s.trim());
  if (!m) return null;
  let location = m[2];
  // '[Book]Sheet name'!A1 -> 'Sheet name'!A1
  if (s.trim().startsWith("'")) location = location.replace(/^(.*)'(!.*)?$/, (_, name, ref) => `'${name}'${ref ?? ''}`);
  return { file: m[1], location };
}

/** Ctrl/Cmd+Click (Ctrl+Enter) on a hyperlink. @param {string} href */
function openLink(href) {
  const internal = parseInternalLink(href);
  if (internal) {
    navigateTo(internal.sheet, internal.ref);
    return;
  }
  // The host resolves `file#location` against the document folder and opens the file.
  const book = workbookLink(href);
  post({ type: 'openLink', href: book ? `${book.file}${book.location ? '#' + book.location : ''}` : href });
}

/** What a hyperlink leads to, for the tooltip and screen readers. @param {string} href */
function linkTarget(href) {
  return parseInternalLink(href) ? `Go to ${href.trim().replace(/^#/, '')}` : href;
}

/**
 * Selects a reference, optionally on another sheet (hidden sheets are revealed for viewing).
 * @param {string | undefined} sheetName @param {string} ref
 * @returns {boolean}
 */
function navigateTo(sheetName, ref) {
  if (!G) return false;
  let index = G.sheet;
  if (sheetName !== undefined) {
    const wanted = sheetName.toLowerCase();
    index = G.meta.sheets.findIndex((s) => s.name.toLowerCase() === wanted);
    if (index < 0) {
      setStatusMessage(`Sheet "${sheetName}" was not found.`, 'warn');
      return false;
    }
  }
  const target = getView(index);
  const rg = parseRangeRef(ref, target);
  if (!rg) {
    setStatusMessage(`"${ref}" is not a valid reference.`, 'warn');
    return false;
  }
  // Excel refuses references into hidden sheets ("Reference isn't valid"); this viewer shows the sheet read-only, as
  // its hidden-sheets menu does, and says so.
  const sm = G.meta.sheets[index];
  const reveals = sm.state !== 'visible' && !G.revealed.has(index);
  if (index !== G.sheet) activateSheet(index);
  const view = activeView();
  // A reference past the used range grows the layout to it (instead of stopping at its last row).
  growLayout(view, rg.r0, rg.c0);
  const L = /** @type {Layout} */ (view.L);
  const active = masterOf(view, visibleRow(L, Math.min(rg.r0, L.nRows - 1)), visibleCol(L, Math.min(rg.c0, L.nCols - 1)));
  const snapped = snapRange(view, rg);
  setSelection(view, [snapped], active);
  if (reveals) setStatusMessage(`Showing the ${hiddenSheetLabel(sm)} "${sm.name}" (Excel does not go to hidden sheets).`, 'info');
  G.dom.scroller.focus({ preventScroll: true });
  return true;
}

/**
 * Parses A1, A1:C5, $A$1, A:C, 3:5 into a range.
 * @param {string} ref @param {SheetView} view
 * @returns {Range | null}
 */
function parseRangeRef(ref, view) {
  const s = ref.replace(/\$/g, '').trim().toUpperCase();
  let m = /^([A-Z]{1,3})(\d{1,7})(?::([A-Z]{1,3})(\d{1,7}))?$/.exec(s);
  if (m) {
    const c0 = colIndex(m[1]);
    const r0 = Number(m[2]) - 1;
    const c1 = m[3] ? colIndex(m[3]) : c0;
    const r1 = m[4] ? Number(m[4]) - 1 : r0;
    if (c0 < 0 || c1 < 0 || r0 < 0 || r1 < 0 || Math.max(r0, r1) >= view.maxR || Math.max(c0, c1) >= view.maxC) return null;
    return { r0: Math.min(r0, r1), c0: Math.min(c0, c1), r1: Math.max(r0, r1), c1: Math.max(c0, c1) };
  }
  m = /^([A-Z]{1,3}):([A-Z]{1,3})$/.exec(s);
  if (m) {
    const c0 = colIndex(m[1]);
    const c1 = colIndex(m[2]);
    if (c0 < 0 || c1 < 0 || Math.max(c0, c1) >= view.maxC) return null;
    return { r0: 0, r1: view.maxR - 1, c0: Math.min(c0, c1), c1: Math.max(c0, c1) };
  }
  m = /^(\d{1,7}):(\d{1,7})$/.exec(s);
  if (m) {
    const r0 = Number(m[1]) - 1;
    const r1 = Number(m[2]) - 1;
    if (r0 < 0 || r1 < 0 || Math.max(r0, r1) >= view.maxR) return null;
    return { r0: Math.min(r0, r1), r1: Math.max(r0, r1), c0: 0, c1: view.maxC - 1 };
  }
  return null;
}

// ----- FILTER -----
// (0.2.2 S5) Column filter, view-only (D-042): it hides rows in THIS panel only and never changes the document. Alt+Down
// on a cell or "Filter…" in the column / cell menu asks the host for the column's values (`filter` without `keep`) and
// shows them as check boxes; OK sends the kept values (`keep`), Clear filter sends `keep: null`; the host answers with the
// rows to hide (`filterResult.hidden`), which the layout gives zero height. Dark launch: only while the host offers
// `sort` (Excel's Sort & Filter group). A reload of the sheet (invalidate with meta) drops the panel's filters.

/**
 * @typedef {object} FilterDialog
 * @property {HTMLElement} el
 * @property {HTMLElement} list
 * @property {HTMLElement} note
 * @property {SheetId} sheetId
 * @property {number} col
 * @property {number} reqId  the value-list request
 * @property {HTMLInputElement} [others]  "Values not listed": only when the host cut the list
 */

/** What a filtered column shows: the values in `keep`, or every value except `drop` (the list was cut). @typedef {{ keep: string[] } | { drop: string[] }} ColumnFilter */

/** @type {FilterDialog | null} */
let filterUi = null;
let filterSeq = 0;
/** Filters applied in this panel: sheet id -> column -> filter. @type {Map<SheetId, Map<number, ColumnFilter>>} */
const panelFilters = new Map();
/** Requests that apply / clear a filter, by reqId. @type {Map<number, { sheetId: SheetId, col: number, filter: ColumnFilter | null }>} */
const filterApplies = new Map();

/** @returns {boolean} the column filter is offered (xlsx, host offers `sort`) */
function canFilter() {
  return xlsxToolsOn() && hasEditKind('sort');
}

/** @param {SheetView} view @param {number} c @returns {ColumnFilter | undefined} the filter of column c */
function columnFilter(view, c) {
  return view.meta.id === undefined ? undefined : panelFilters.get(view.meta.id)?.get(c);
}

/**
 * Opens the filter dialog of column `c` under its header and asks the host for the values.
 * @param {SheetView} view @param {number} c @returns {boolean} false when filtering is not offered
 */
function openFilter(view, c) {
  const g = G;
  if (!g || !canFilter() || view.meta.id === undefined || !view.L) return false;
  closeFilter(false);
  closeMenu();
  const sheetId = view.meta.id;
  const reqId = ++filterSeq;
  const filtered = !!columnFilter(view, c);
  const list = h('div', { class: 'fv-filter-list', role: 'group', 'aria-label': 'Values' });
  const note = h('div', { class: 'fv-filter-note', role: 'status', 'aria-live': 'polite' }, 'Loading the values…');
  /** @param {string} text @param {() => void} run @param {boolean} [primary] */
  const button = (text, run, primary = false) => h('button', { class: primary ? 'fv-btn' : 'fv-btn fv-btn-secondary', type: 'button', onclick: run }, text);
  const el = h(
    'div',
    { class: 'fv-filter fv-dialog', role: 'dialog', 'aria-modal': 'true', 'aria-label': `Filter column ${colName(c)}`, tabindex: '-1', dir: view.L.rtl ? 'rtl' : 'ltr' },
    h('div', { class: 'fv-filter-title fv-dialog-title', 'aria-hidden': 'true' }, `Filter column ${colName(c)}`),
    note,
    list,
    h(
      'div',
      { class: 'fv-filter-buttons' },
      button('OK', () => applyFilterDialog(), true),
      button('Cancel', () => closeFilter(true)),
      filtered ? button('Clear filter', () => clearFilter(view, c)) : null,
    ),
  );
  el.addEventListener('keydown', (e) => {
    if (trapTab(el, e)) return;
    if (e.key === 'Escape') closeFilter(true);
    else if (e.key === 'Enter' && !(e.target instanceof HTMLButtonElement)) applyFilterDialog();
    else return;
    e.preventDefault();
    e.stopPropagation();
  });
  el.addEventListener('focusout', (e) => {
    const to = /** @type {Node | null} */ (e.relatedTarget);
    if (filterUi && filterUi.el === el && to && !el.contains(to)) closeFilter(false);
  });
  filterUi = { el, list, note, sheetId, col: c, reqId };
  root.appendChild(el);
  // Under the column's header cell (screen coordinates: mirrored on a right-to-left sheet).
  const L = view.L;
  const sc = g.dom.scroller;
  const rect = sc.getBoundingClientRect();
  const vx = L.hdrW + L.colLeft[c] - (c >= L.fc ? sc.scrollLeft : 0);
  const x = view.L.rtl ? clientXOf(rect, vx) - el.offsetWidth : clientXOf(rect, vx);
  el.style.left = `${clamp(x, 4, Math.max(4, window.innerWidth - el.offsetWidth - 4))}px`;
  el.style.top = `${clamp(rect.top + L.hdrH, 4, Math.max(4, window.innerHeight - el.offsetHeight - 4))}px`;
  el.focus({ preventScroll: true });
  post({ type: 'filter', reqId, sheetId, col: c });
  return true;
}

/**
 * Tab / Shift+Tab in a modal dialog: from the last control back to the first (and the other way).
 * @param {HTMLElement} el @param {KeyboardEvent} e @returns {boolean} true when handled
 */
function trapTab(el, e) {
  if (e.key !== 'Tab' || e.ctrlKey || e.altKey || e.metaKey) return false;
  const list = /** @type {HTMLElement[]} */ ([...el.querySelectorAll('input, button')]).filter((x) => x.offsetParent !== null && !(/** @type {HTMLButtonElement} */ (x).disabled));
  const at = list.indexOf(/** @type {HTMLElement} */ (document.activeElement));
  if (!list.length || (e.shiftKey ? at > 0 : at >= 0 && at < list.length - 1)) return false;
  e.preventDefault();
  e.stopPropagation();
  list[e.shiftKey ? list.length - 1 : 0].focus();
  return true;
}

/** @param {boolean} focusGrid give the focus back to the grid (Escape, Cancel, OK) */
function closeFilter(focusGrid) {
  const ui = filterUi;
  if (!ui) return;
  filterUi = null;
  ui.el.remove();
  if (focusGrid) G?.dom.scroller.focus({ preventScroll: true });
}

/** Excel's filter treats these texts as one value: case and spaces at the ends do not matter (same as the host's filterKey). @param {string} text */
const filterKey = (text) => text.replace(/^ +| +$/g, '').toUpperCase();

/** The value list arrived: one check box per value (checked = shown), "Select all" first. @param {FilterDialog} ui @param {FilterResultMessage} msg */
function fillFilterDialog(ui, msg) {
  const view = G?.views.get(sheetIndexById(ui.sheetId));
  const kept = view ? columnFilter(view, ui.col) : undefined;
  const named = kept && new Set(('keep' in kept ? kept.keep : kept.drop).map(filterKey));
  /** @param {string} text */
  const isShown = (text) => !kept || !named || named.has(filterKey(text)) === 'keep' in kept;
  const values = msg.values ?? [];
  ui.note.textContent = msg.error ? msg.error : msg.truncated ? 'Only the first values are listed.' : values.length ? '' : 'This column has no values.';
  ui.note.hidden = ui.note.textContent === '';
  /** @param {string} text @param {boolean} checked @param {string} [value] @param {number} [count] */
  const box = (text, checked, value, count) => {
    const input = /** @type {HTMLInputElement} */ (h('input', { type: 'checkbox', dataset: value !== undefined ? { value } : {} }));
    input.checked = checked;
    // <bdi>: on a right-to-left sheet the value keeps its own direction and does not mix with the count.
    return { label: h('label', { class: 'fv-filter-item' }, input, h('bdi', { class: 'fv-filter-value' }, text), count === undefined ? null : h('bdi', { class: 'fv-filter-count' }, ` (${formatCount(count)})`)), input };
  };
  const all = box('Select all', true);
  const items = values.map((v) => box(v.text === '' ? '(Blanks)' : v.text, isShown(v.text), v.text, v.count));
  if (msg.truncated) {
    const others = box('(Values not listed)', !kept || 'drop' in kept);
    ui.others = others.input;
    items.push(others);
  }
  const sync = () => {
    const on = items.filter((i) => i.input.checked).length;
    all.input.checked = on === items.length;
    all.input.indeterminate = on > 0 && on < items.length;
  };
  all.input.addEventListener('change', () => {
    for (const i of items) i.input.checked = all.input.checked;
    sync();
  });
  for (const i of items) i.input.addEventListener('change', sync);
  sync();
  ui.list.replaceChildren(all.label, ...items.map((i) => i.label));
  // Taller now: keep it inside the panel (it was placed while it showed only "Loading").
  const top = parseFloat(ui.el.style.top) || 4;
  ui.el.style.top = `${clamp(top, 4, Math.max(4, window.innerHeight - ui.el.offsetHeight - 4))}px`;
  if (document.activeElement === ui.el) all.input.focus({ preventScroll: true });
}

/** OK: the checked values are kept (all checked = no filter). */
function applyFilterDialog() {
  const ui = filterUi;
  if (!ui) return;
  const boxes = /** @type {HTMLInputElement[]} */ ([...ui.list.querySelectorAll('input[data-value]')]);
  if (!boxes.length) {
    closeFilter(true);
    return;
  }
  const keep = boxes.filter((b) => b.checked).map((b) => b.dataset.value ?? '');
  const others = !!ui.others?.checked; // the values that did not fit in the list stay: name the hidden ones
  if (keep.length === 0 && !others) {
    ui.note.hidden = false;
    ui.note.textContent = 'Choose at least one value.';
    return;
  }
  closeFilter(true);
  const everything = keep.length === boxes.length && (others || !ui.others);
  sendFilter(ui.sheetId, ui.col, everything ? null : others ? { drop: boxes.filter((b) => !b.checked).map((b) => b.dataset.value ?? '') } : { keep });
}

/** @param {SheetId} sheetId @param {number} col @param {ColumnFilter | null} filter  null = clear */
function sendFilter(sheetId, col, filter) {
  const reqId = ++filterSeq;
  filterApplies.set(reqId, { sheetId, col, filter });
  post({ type: 'filter', reqId, sheetId, col, ...(filter ?? { keep: null }) });
}

/** Clear filter (dialog button, menu item). @param {SheetView} view @param {number} c */
function clearFilter(view, c) {
  closeFilter(true);
  if (view.meta.id !== undefined) sendFilter(view.meta.id, c, null);
}

/** @param {FilterResultMessage} msg */
function onFilterResult(msg) {
  const g = G;
  if (!g) return;
  if (filterUi && msg.reqId === filterUi.reqId) {
    fillFilterDialog(filterUi, msg);
    return;
  }
  const ap = filterApplies.get(msg.reqId);
  if (!ap) return;
  filterApplies.delete(msg.reqId);
  if (msg.error) {
    setStatusMessage(msg.error, 'warn');
    return;
  }
  let cols = panelFilters.get(ap.sheetId);
  if (ap.filter) {
    if (!cols) panelFilters.set(ap.sheetId, (cols = new Map()));
    cols.set(ap.col, ap.filter);
  } else if (cols) {
    cols.delete(ap.col);
    if (!cols.size) panelFilters.delete(ap.sheetId);
  }
  const hidden = msg.hidden ?? [];
  const view = g.views.get(sheetIndexById(ap.sheetId));
  if (view) {
    view.filterHidden = hidden.length ? hidden.map(([a, b]) => /** @type {[number, number]} */ ([a, b])) : undefined;
    relayoutView(view);
    leaveFilterHiddenRow(view);
  }
  updateFilterStatus();
  announceActive();
  let n = 0;
  for (const [a, b] of hidden) n += Math.max(0, b - a);
  setStatusMessage(ap.filter ? `Filter on column ${colName(ap.col)}: ${countOf(n, 'row')} hidden.` : n ? `Filter on column ${colName(ap.col)} cleared; ${countOf(n, 'row')} still hidden.` : 'Filter cleared.', 'info');
}

/**
 * True, with a message, when `intent` would change rows this panel's filter hides. Excel changes only the shown rows
 * of a filtered range; the host does not know this filter (D-042), so such an edit is blocked, never sent.
 * Whole columns (insert / delete columns) are not blocked: Excel changes them whole too.
 * @param {EditIntent} intent
 */
function hitsFilterHidden(intent) {
  if (!G || !('sheetId' in intent)) return false;
  const hidden = G.views.get(sheetIndexById(intent.sheetId))?.filterHidden;
  if (!hidden) return false;
  /** @type {[number, number][]} rows [first, last] the edit changes */
  let rows = [];
  if (intent.kind === 'clear' || intent.kind === 'style') rows = intent.ranges.map((rg) => [rg.r0, rg.r1]);
  else if (intent.kind === 'merge' || intent.kind === 'unmerge' || intent.kind === 'sort') rows = [[intent.range.r0, intent.range.r1]];
  else if (intent.kind === 'insertRows' || intent.kind === 'deleteRows') rows = [[intent.at, intent.at + intent.count - 1]];
  else if (intent.kind === 'resize' && intent.axis === 'row') rows = intent.index.map((i) => [i, i]);
  const hit = rows.some(([a, b]) => hidden.some(([h0, h1]) => h0 <= b && h1 > a));
  if (hit) setStatusMessage('Not changed: the selection includes rows hidden by the filter. Select only the shown rows, or clear the filter.', 'warn');
  return hit;
}

/** After a filter: an active cell on a hidden row moves to the nearest shown row of its column (below first). @param {SheetView} view */
function leaveFilterHiddenRow(view) {
  const hidden = view.filterHidden;
  const a = view.sel.active;
  /** @param {number} r */
  const shown = (r) => r >= 0 && r < view.maxR && !hidden?.some(([h0, h1]) => r >= h0 && r < h1);
  if (!hidden || shown(a.r)) return;
  for (let d = 1; a.r + d < view.maxR || a.r - d >= 0; d++) {
    const r = shown(a.r + d) ? a.r + d : shown(a.r - d) ? a.r - d : -1;
    if (r < 0) continue;
    selectCell(view, r, a.c);
    scrollCellIntoView(view, r, a.c);
    return;
  }
}

/** The sheets were reloaded (invalidate with meta): the panel's filters and the dialog go. */
function resetFilters() {
  closeFilter(false);
  if (panelFilters.size) setStatusMessage('The workbook changed: the filter was cleared.', 'info');
  panelFilters.clear();
  filterApplies.clear();
}

/** A sheet's layout is rebuilt for new sizes (filter, resize); scroll position and selection stay. @param {SheetView} view */
function relayoutView(view) {
  const g = G;
  if (!g) return;
  if (view.index !== g.sheet || !view.L) {
    view.L = null;
    return;
  }
  const top = virtualScrollTop();
  const left = g.dom.scroller.scrollLeft;
  view.L = null;
  applyLayout(view);
  setVirtualScroll(view, top, left);
  g.selVersion++;
  scheduleRender();
}

// ----- RESIZE -----
// (0.2.2 S5) Row height / column width by dragging the edge of a header (Excel): the resize zones come from a hitTest
// hook (resizeHitTest, in scroller coordinates, so frozen bands and right-to-left sheets need nothing special), a line
// over the grid follows the pointer, and the release sends ONE `resize` (px at 100 %; every selected whole row / column
// when the edge belongs to one of them). The new size shows at once and goes back when the host refuses it. A
// double-click on an edge auto-fits: `measure` gets the column's longest texts from the host, measured here with the
// cells' fonts. Dark launch: only while the host offers `resize`.

/** Half width of a resize zone, px. */
const RESIZE_ZONE = 4;
/** Text padding of an auto-fit column (Excel adds a few px around the text), px. */
const AUTOFIT_PAD = 10;

/**
 * @typedef {object} ResizeDrag
 * @property {SheetView} view
 * @property {'row' | 'col'} axis
 * @property {number[]} indexes
 * @property {number} start   clientX / clientY at the press
 * @property {number} orig    size at the press, px at the current zoom
 * @property {number} size
 * @property {number} edge    scroller coordinate of the edge at the press
 * @property {HTMLElement} line
 * @property {HTMLElement} tip
 * @property {() => void} stop
 */

/** @type {ResizeDrag | null} */
let resizeDrag = null;
/** Auto-fit requests by reqId. @type {Map<number, { sheetId: SheetId, axis: 'row' | 'col' }>} */
const measureReqs = new Map();
let measureSeq = 0;

/**
 * The hitTest hook: the row / column edge under a scroller point, or null (no zone, or the host does not offer resize).
 * @param {number} vx @param {number} vy @returns {{ axis: 'row' | 'col', index: number, edge: number } | null}
 */
function resizeHitTest(vx, vy) {
  const g = G;
  if (!g || !xlsxToolsOn() || !hasEditKind('resize')) return null;
  const L = activeView().L;
  if (!L) return null;
  const sc = g.dom.scroller;
  if (vy < L.hdrH && vx >= L.hdrW && vx < sc.clientWidth) {
    const c = edgeIndex(L.colLeft, L.nCols, vx, L.B, L.hdrW, L.fc, sc.scrollLeft);
    if (c < 0) return null;
    return { axis: 'col', index: c, edge: L.hdrW + L.colLeft[c + 1] - (c >= L.fc ? sc.scrollLeft : 0) };
  }
  if (vx < L.hdrW && vy >= L.hdrH && vy < sc.clientHeight) {
    const top = virtualScrollTop();
    const r = edgeIndex(L.rowTop, L.nRows, vy, L.A, L.hdrH, L.fr, top);
    if (r < 0) return null;
    return { axis: 'row', index: r, edge: L.hdrH + L.rowTop[r + 1] - (r >= L.fr ? top : 0) };
  }
  return null;
}

/**
 * The row / column whose END edge is within RESIZE_ZONE of `v` (one axis), -1 when none. A zero-size (hidden) entry is
 * never picked: its edge is the previous entry's.
 * @param {Float64Array} prefix @param {number} n @param {number} v scroller coordinate @param {number} band frozen band end
 * @param {number} hdr header size @param {number} frozen frozen count @param {number} scroll
 */
function edgeIndex(prefix, n, v, band, hdr, frozen, scroll) {
  const at = (/** @type {number} */ i) => hdr + prefix[i + 1] - (i >= frozen ? scroll : 0);
  // The frozen band's last edge stays where it is drawn while the rest scrolls under it.
  if (frozen > 0 && Math.abs(v - band) <= RESIZE_ZONE) {
    let i = frozen - 1;
    while (i > 0 && prefix[i + 1] === prefix[i]) i--;
    return prefix[i + 1] > prefix[i] ? i : -1;
  }
  const pos = v < band ? v - hdr : v - hdr + scroll;
  let i = findIndex(prefix, n, pos);
  if (Math.abs(at(i) - v) > RESIZE_ZONE) {
    i--;
    while (i >= 0 && prefix[i + 1] === prefix[i]) i--;
    if (i < 0 || Math.abs(at(i) - v) > RESIZE_ZONE) return -1;
  }
  return prefix[i + 1] > prefix[i] ? i : -1;
}

/** The resize cursor over an edge (called on every grid hover). @param {number} vx @param {number} vy */
function resizeHover(vx, vy) {
  const g = G;
  if (!g || resizeDrag) return;
  const hit = vx >= 0 && vy >= 0 ? resizeHitTest(vx, vy) : null;
  g.dom.scroller.classList.toggle('fv-resize-col', hit?.axis === 'col');
  g.dom.scroller.classList.toggle('fv-resize-row', hit?.axis === 'row');
}

/**
 * The mousedown hook: a press on an edge starts a resize (a double-click auto-fits) instead of a selection.
 * @param {MouseEvent} e @param {number} vx @param {number} vy @returns {boolean} true when the press was a resize
 */
function resizeMouseDown(e, vx, vy) {
  const g = G;
  if (!g || e.button !== 0) return false;
  const hit = resizeHitTest(vx, vy);
  if (!hit) return false;
  e.preventDefault();
  g.dom.scroller.focus({ preventScroll: true });
  const view = activeView();
  const L = /** @type {Layout} */ (view.L);
  const indexes = resizeTargets(view, hit.axis, hit.index);
  if (!indexes.length) {
    setStatusMessage(`Too many ${hit.axis === 'col' ? 'columns' : 'rows'} are selected to resize at once (max ${formatCount(RESIZE_MAX_LINES)}).`, 'warn');
    return true;
  }
  if (e.detail >= 2) {
    autoFit(view, hit.axis, indexes);
    return true;
  }
  const rect = g.dom.scroller.getBoundingClientRect();
  const orig = hit.axis === 'col' ? colWidth(L, hit.index) : rowHeight(L, hit.index);
  const line = h('div', { class: `fv-resize-line fv-resize-line-${hit.axis}`, 'aria-hidden': 'true' });
  // The tip changes on every move: screen readers hear only the final size (endResize).
  const tip = h('div', { class: 'fv-resize-tip fv-tooltip', 'aria-hidden': 'true' });
  root.append(line, tip);
  /** @param {MouseEvent} ev */
  const move = (ev) => onResizeMove(ev);
  const up = () => endResize(true);
  const key = escapeCancels(() => endResize(false));
  window.addEventListener('mousemove', move, true);
  window.addEventListener('mouseup', up, true);
  window.addEventListener('keydown', key, true);
  resizeDrag = {
    view,
    axis: hit.axis,
    indexes,
    start: hit.axis === 'col' ? e.clientX : e.clientY,
    orig,
    size: orig,
    edge: hit.edge,
    line,
    tip,
    stop: () => {
      window.removeEventListener('mousemove', move, true);
      window.removeEventListener('mouseup', up, true);
      window.removeEventListener('keydown', key, true);
    },
  };
  document.body.classList.add(`fv-resizing-${hit.axis}`);
  placeResizeLine(rect);
  return true;
}

/** Excel's largest column width (255 characters) and row height (409 pt) in px; planResize refuses larger sizes. */
const MAX_COL_PX = 1785;
const MAX_ROW_PX = 546;
/** The most rows (columns) one resize changes; more is refused with a message, never cut short silently. */
const RESIZE_MAX_LINES = 10000;

/** A keydown listener (capture) that runs `cancel` on Escape, as Excel cancels a drag. @param {() => void} cancel */
function escapeCancels(cancel) {
  return (/** @type {KeyboardEvent} */ e) => {
    if (e.key !== 'Escape') return;
    e.preventDefault();
    e.stopPropagation();
    cancel();
  };
}

/**
 * Every selected whole column (row) when the edge belongs to one of them, else the one; [] when more than
 * RESIZE_MAX_LINES. @param {SheetView} view @param {'row' | 'col'} axis @param {number} index
 */
function resizeTargets(view, axis, index) {
  const full = view.sel.ranges.filter((rg) => (axis === 'col' ? isFullCols(view, rg) && index >= rg.c0 && index <= rg.c1 : isFullRows(view, rg) && index >= rg.r0 && index <= rg.r1));
  if (!full.length) return [index];
  /** @type {Set<number>} */
  const out = new Set();
  for (const rg of view.sel.ranges) {
    if (axis === 'col' ? !isFullCols(view, rg) : !isFullRows(view, rg)) continue;
    const [a, b] = axis === 'col' ? [rg.c0, rg.c1] : [rg.r0, rg.r1];
    for (let i = a; i <= b; i++) {
      out.add(i);
      if (out.size > RESIZE_MAX_LINES) return [];
    }
  }
  return [...out].sort((x, y) => x - y);
}

/** @param {MouseEvent} e */
function onResizeMove(e) {
  const d = resizeDrag;
  if (!d || !G) return;
  if (!(e.buttons & 1)) {
    endResize(false);
    return;
  }
  const rtl = !!d.view.L?.rtl;
  const delta = d.axis === 'col' ? (rtl ? d.start - e.clientX : e.clientX - d.start) : e.clientY - d.start;
  d.size = clamp(d.orig + delta, 0, (d.axis === 'col' ? MAX_COL_PX : MAX_ROW_PX) * (d.view.L?.z || 1));
  placeResizeLine(G.dom.scroller.getBoundingClientRect());
}

/** The line at the dragged edge and the size tip next to it. @param {DOMRect} rect the scroller's */
function placeResizeLine(rect) {
  const d = resizeDrag;
  if (!d) return;
  const z = d.view.L?.z || 1;
  const v = d.edge + d.size - d.orig;
  if (d.axis === 'col') {
    const x = clientXOf(rect, v);
    d.line.style.left = `${Math.round(x) - 1}px`;
    d.line.style.top = `${Math.round(rect.top)}px`;
    d.line.style.height = `${Math.round(rect.height)}px`;
    d.tip.textContent = `Width: ${Math.round(d.size / z)} px`;
    d.tip.style.left = `${Math.round(x) + 6}px`;
    d.tip.style.top = `${Math.round(rect.top) + 2}px`;
  } else {
    const y = rect.top + v;
    d.line.style.top = `${Math.round(y) - 1}px`;
    d.line.style.left = `${Math.round(rect.left)}px`;
    d.line.style.width = `${Math.round(rect.width)}px`;
    d.tip.textContent = `Height: ${Math.round(d.size / z)} px`;
    d.tip.style.top = `${Math.round(y) + 4}px`;
    d.tip.style.left = `${Math.round(rect.left) + 2}px`;
  }
}

/** @param {boolean} apply send the new size (false: cancelled) */
function endResize(apply) {
  const d = resizeDrag;
  if (!d) return;
  resizeDrag = null;
  d.stop();
  d.line.remove();
  d.tip.remove();
  document.body.classList.remove('fv-resizing-col', 'fv-resizing-row');
  if (!apply) return;
  const z = d.view.L?.z || 1;
  const px = Math.round(d.size / z);
  if (px === Math.round(d.orig / z)) return;
  setStatusMessage(`${d.axis === 'col' ? 'Width' : 'Height'}: ${px} px`, 'info');
  sendResize(d.view, d.axis, d.indexes, px);
}

/**
 * One resize intent; the sizes show at once and go back on a refusal.
 * @param {SheetView} view @param {'row' | 'col'} axis @param {number[]} indexes @param {number} px
 */
function sendResize(view, axis, indexes, px) {
  const sheetId = view.meta.id;
  if (sheetId === undefined || !hasEditKind('resize') || hitsFilterHidden({ kind: 'resize', sheetId, axis, index: indexes, size: px })) return;
  const sm = view.meta;
  const table = axis === 'col' ? sm.cols : sm.rows;
  /** @type {[string, () => void][]} */
  const parts = indexes.map((i) => {
    const info = table[i];
    return [`size:${sheetId}:${axis}:${i}`, () => (info === undefined ? delete table[i] : (table[i] = info))];
  });
  for (const i of indexes) table[i] = axis === 'col' ? { ...sm.cols[i], w: px, hidden: px === 0 ? true : undefined } : { ...sm.rows[i], h: px, hidden: px === 0 ? true : undefined };
  relayoutView(view);
  sendUiEdit({ kind: 'resize', sheetId, axis, index: indexes.slice(), size: px }, parts, () => relayoutView(view));
}

/**
 * Auto-fit of one row / column through `measure` (the host answers with its longest texts; see onColumnTexts).
 * Several are refused: each can need its own size, and one resize intent carries one size, so it would take one edit
 * (one undo step) per row / column, where Excel takes one.
 * @param {SheetView} view @param {'row' | 'col'} axis @param {number[]} indexes
 */
function autoFit(view, axis, indexes) {
  const sheetId = view.meta.id;
  if (sheetId === undefined || !hasEditKind('resize') || !indexes.length) return;
  if (indexes.length > 1) {
    setStatusMessage(`Auto-fit one ${axis === 'col' ? 'column' : 'row'} at a time: several in one step are not supported yet.`, 'info');
    return;
  }
  const reqId = ++measureSeq;
  measureReqs.set(reqId, { sheetId, axis });
  post({ type: 'measure', reqId, sheetId, axis, index: indexes[0] });
}

/** The texts of an auto-fit arrived: the width (height) that fits the longest one, sent as a resize. @param {ColumnTextsMessage} msg */
function onColumnTexts(msg) {
  const g = G;
  const req = measureReqs.get(msg.reqId);
  if (!g || !req) return;
  measureReqs.delete(msg.reqId);
  if (msg.error) {
    setStatusMessage(msg.error, 'warn');
    return;
  }
  const view = g.views.get(sheetIndexById(req.sheetId));
  if (!view) return;
  let size = 0;
  for (const t of msg.texts) {
    const st = styleInfoRaw(g.styles[t.s ?? 0] || {}, 1);
    const lines = t.text.split('\n');
    if (req.axis === 'col') for (const line of lines) size = Math.max(size, measureText(st.font, line));
    else size = Math.max(size, lines.length * Math.ceil(st.fontPx * 1.25));
  }
  if (req.axis === 'col') size = msg.texts.length ? Math.ceil(size) + AUTOFIT_PAD : Math.round(view.meta.defaultColWidth || 64);
  else size = Math.max(Math.round(view.meta.defaultRowHeight || 20), size + 4);
  sendResize(view, req.axis, [msg.index], Math.min(size, req.axis === 'col' ? MAX_COL_PX : MAX_ROW_PX));
}

/** The open Column width / Row height box (Excel's Format > Column Width), or null. @type {HTMLElement | null} */
let sizeDialog = null;

/**
 * The keyboard way to resize: a box with the size in px (the first line's size filled in); OK sends one resize for
 * all `indexes`. @param {SheetView} view @param {'row' | 'col'} axis @param {number[]} indexes
 */
function openSizeDialog(view, axis, indexes) {
  const g = G;
  const L = view.L;
  if (!g || !L || !indexes.length) return;
  closeSizeDialog(false);
  closeMenu();
  const col = axis === 'col';
  const max = col ? MAX_COL_PX : MAX_ROW_PX;
  const title = col ? 'Column width' : 'Row height';
  const now = Math.round((col ? colWidth(L, indexes[0]) : rowHeight(L, indexes[0])) / (L.z || 1));
  const input = /** @type {HTMLInputElement} */ (h('input', { class: 'fv-size-input fv-field', type: 'text', inputmode: 'numeric', value: String(now), 'aria-label': col ? 'Width in pixels' : 'Height in pixels', autocomplete: 'off' }));
  const note = h('div', { class: 'fv-filter-note fv-size-note', role: 'status', 'aria-live': 'polite' });
  const ok = () => {
    const px = /^\d+$/.test(input.value.trim()) ? Number(input.value.trim()) : -1;
    if (px < 0 || px > max) {
      note.textContent = `Type a whole number from 0 to ${max}.`;
      input.focus();
      return;
    }
    closeSizeDialog(true);
    sendResize(view, axis, indexes, px);
  };
  /** @param {string} text @param {() => void} run @param {boolean} [primary] */
  const button = (text, run, primary = false) => h('button', { class: primary ? 'fv-btn' : 'fv-btn fv-btn-secondary', type: 'button', onclick: run }, text);
  const el = h(
    'div',
    { class: 'fv-filter fv-size fv-dialog', role: 'dialog', 'aria-modal': 'true', 'aria-label': title, tabindex: '-1', dir: L.rtl ? 'rtl' : 'ltr' },
    h('div', { class: 'fv-filter-title fv-dialog-title', 'aria-hidden': 'true' }, `${title} (px)`),
    input,
    note,
    h('div', { class: 'fv-filter-buttons' }, button('OK', ok, true), button('Cancel', () => closeSizeDialog(true))),
  );
  el.addEventListener('keydown', (e) => {
    if (e.isComposing || trapTab(el, e)) return;
    if (e.key === 'Escape') closeSizeDialog(true);
    else if (e.key === 'Enter' && !(e.target instanceof HTMLButtonElement)) ok();
    else return;
    e.preventDefault();
    e.stopPropagation();
  });
  el.addEventListener('focusout', (e) => {
    const to = /** @type {Node | null} */ (e.relatedTarget);
    if (sizeDialog === el && to && !el.contains(to)) closeSizeDialog(false);
  });
  sizeDialog = el;
  root.appendChild(el);
  const rect = g.dom.scroller.getBoundingClientRect();
  const x = clientXOf(rect, L.hdrW + 8);
  el.style.left = `${clamp(L.rtl ? x - el.offsetWidth : x, 4, Math.max(4, window.innerWidth - el.offsetWidth - 4))}px`;
  el.style.top = `${clamp(rect.top + L.hdrH + 8, 4, Math.max(4, window.innerHeight - el.offsetHeight - 4))}px`;
  input.focus();
  input.select();
}

/** @param {boolean} focusGrid give the focus back to the grid (Escape, Cancel, OK) */
function closeSizeDialog(focusGrid) {
  const el = sizeDialog;
  if (!el) return;
  sizeDialog = null;
  el.remove();
  if (focusGrid) G?.dom.scroller.focus({ preventScroll: true });
}

/** Resize, auto-fit and their requests end (view disposed or reloaded). */
function cancelResize() {
  endResize(false);
  closeSizeDialog(false);
  measureReqs.clear();
}

// ----- VIEW STATE -----

/** Snapshot of per-sheet view state (persisted with vscode.setState). */
function snapshotState() {
  const g = /** @type {GridState} */ (G);
  /** @type {Record<string, any>} */
  const sheets = { ...(g.saved?.sheets || {}) };
  for (const v of g.views.values()) {
    sheets[sheetKey(v.meta)] = {
      st: Math.round(v.scrollTop),
      sl: Math.round(v.scrollLeft),
      z: v.zoom,
      sel: { ranges: v.sel.ranges.slice(0, 64), active: v.sel.active, anchor: v.sel.anchor, cursor: v.sel.cursor },
    };
  }
  // Hidden sheets revealed for viewing (one of them may be the active sheet). While the workbook has no worksheets
  // (sheet -1 after an invalidate), the last active / revealed sheets are kept for when worksheets come back.
  if (g.sheet < 0 && g.saved) return { file: g.fileName, activeSheet: g.saved.activeSheet, revealed: g.saved.revealed, sheets };
  const revealed = [...g.revealed].map((i) => g.meta.sheets[i]).filter((sm) => sm !== undefined).map(sheetKey);
  const active = g.meta.sheets[g.sheet];
  return { file: g.fileName, activeSheet: active ? sheetKey(active) : undefined, revealed, sheets };
}

/**
 * The key of a sheet in the persisted view state: its stable id (survives a rename), else its name (0.1.2 states and
 * files without ids). A state saved by name is still found.
 * @param {SheetMeta} sm
 */
function sheetKey(sm) {
  return sm.id !== undefined ? `id:${sm.id}` : sm.name;
}

const saveGridState = debounce(() => {
  if (!G || G.sheet < 0) return;
  G.saved = snapshotState();
  setStateKey('grid', G.saved);
}, 400);

// ===== SHEET TABS =====

function buildTabBar() {
  const prev = /** @type {HTMLButtonElement} */ (
    h('button', { class: 'fv-icon-btn fv-tab-scroll', type: 'button', title: 'Scroll tabs left', 'aria-label': 'Scroll tabs left', onclick: () => scrollTabs(-1) }, icon(ICONS.chevronLeft))
  );
  const next = /** @type {HTMLButtonElement} */ (
    h('button', { class: 'fv-icon-btn fv-tab-scroll', type: 'button', title: 'Scroll tabs right', 'aria-label': 'Scroll tabs right', onclick: () => scrollTabs(1) }, icon(ICONS.chevronRight))
  );
  const nav = h('div', { class: 'fv-tab-nav' }, prev, next);
  const strip = h('div', { class: 'fv-tabs', role: 'tablist', 'aria-label': 'Sheets' });
  strip.addEventListener('scroll', () => updateTabArrows(), { passive: true });
  strip.addEventListener(
    'wheel',
    (e) => {
      // A vertical wheel scrolls towards the later tabs (to the left in a right-to-left bar).
      const delta = Math.abs(e.deltaX) > Math.abs(e.deltaY) ? e.deltaX : tabsRtl() ? -e.deltaY : e.deltaY;
      if (!delta || strip.scrollWidth <= strip.clientWidth) return;
      e.preventDefault();
      strip.scrollLeft += delta;
    },
    { passive: false },
  );
  strip.addEventListener('keydown', onTabKeyDown);
  const hiddenBtn = /** @type {HTMLButtonElement} */ (
    h(
      'button',
      {
        class: 'fv-icon-btn fv-hidden-btn',
        type: 'button',
        title: 'Hidden sheets',
        'aria-label': 'Hidden sheets',
        'aria-haspopup': 'menu',
        'aria-expanded': 'false',
        hidden: true,
        onclick: () => toggleHiddenMenu(),
        // Menu button keys: Down / Up open the menu on its first / last item.
        onkeydown: (/** @type {KeyboardEvent} */ e) => {
          if ((e.key !== 'ArrowDown' && e.key !== 'ArrowUp') || e.ctrlKey || e.altKey || e.metaKey || G?.dom.menu) return;
          e.preventDefault();
          toggleHiddenMenu(e.key === 'ArrowUp');
        },
      },
      icon(ICONS.eyeClosed),
    )
  );
  // (0.2.2) New sheet, at the end (shown while the host offers sheetAdd: updateTabTools)
  const addBtn = /** @type {HTMLButtonElement} */ (
    h('button', { class: 'fv-icon-btn fv-tab-add', type: 'button', title: 'New sheet', 'aria-label': 'New sheet', hidden: true, onclick: () => G && addNewSheet({ kind: 'sheetAdd', index: G.meta.sheets.length }) }, icon(ICONS.plus))
  );
  const bar = h('div', { class: 'fv-tabbar' }, nav, strip, addBtn, hiddenBtn);
  return { bar, nav, strip, prev, next, hiddenBtn, addBtn };
}

/** Rebuilds the tab strip (visible sheets + hidden sheets revealed for viewing). */
function renderTabs() {
  if (!G || tabsBusy()) return;
  const d = G.dom;
  /** @type {HTMLElement[]} */
  const tabs = [];
  let hiddenCount = 0;
  for (const sm of G.meta.sheets) {
    if (sm.state !== 'visible') hiddenCount++;
    const revealed = sm.state !== 'visible' && G.revealed.has(sm.index);
    if (sm.state !== 'visible' && !revealed) continue;
    const active = sm.index === G.sheet;
    const tab = h(
      'button',
      {
        class: `fv-tab${active ? ' fv-tab-active' : ''}${revealed ? ' fv-tab-hidden' : ''}${sm.tabColor ? ' fv-tab-colored' : ''}`,
        type: 'button',
        role: 'tab',
        'aria-selected': String(active),
        tabindex: active ? '0' : '-1',
        title: revealed ? `${sm.name} (${hiddenSheetLabel(sm)})` : sm.name,
        // Screen readers hear what the italic label and the dashed mark show.
        'aria-label': revealed ? `${sm.name}, ${hiddenSheetLabel(sm)}` : null,
        dataset: { index: String(sm.index), ...(sm.id != null ? { id: String(sm.id) } : {}) },
        onclick: () => {
          if (tabDragEndAt && Date.now() - tabDragEndAt < 300) return; // the end of a tab drag (SHEET TABS: drag)
          activateSheet(sm.index);
          G?.dom.scroller.focus({ preventScroll: true });
        },
        onmousedown: (/** @type {MouseEvent} */ e) => onTabMouseDown(sm.index, e),
        oncontextmenu: (/** @type {MouseEvent} */ e) => onTabContextMenu(sm.index, e),
      },
      h('span', { class: 'fv-tab-label', dataset: { label: sm.name } }, sm.name),
    );
    if (sm.tabColor) tab.style.setProperty('--fv-tab-color', sm.tabColor);
    tabs.push(tab);
  }
  // A focused tab keeps the focus (by sheet id): the host's answer to a tab edit comes while the user is on the tab.
  const focused = /** @type {HTMLElement | null} */ (document.activeElement);
  const focusId = focused && d.tabStrip.contains(focused) ? focused.dataset.id ?? '' : undefined;
  d.tabStrip.replaceChildren(...tabs);
  if (focusId !== undefined) (tabs.find((t) => t.dataset.id === focusId) ?? tabs.find((t) => t.classList.contains('fv-tab-active')) ?? d.scroller).focus({ preventScroll: true });
  // Like Excel, a right-to-left sheet mirrors the tab bar: tabs start at the right (the formula bar stays as is).
  d.tabBar.dir = isRtl() ? 'rtl' : 'ltr';
  // Every hidden sheet of the workbook counts, also those shown as tabs: the menu lists them all.
  d.hiddenBtn.hidden = hiddenCount === 0;
  d.hiddenBtn.title = `Hidden sheets (${hiddenCount})`;
  d.hiddenBtn.setAttribute('aria-label', d.hiddenBtn.title);
  updateTabArrows();
  const activeTab = /** @type {HTMLElement | null} */ (d.tabStrip.querySelector('.fv-tab-active'));
  if (activeTab) ensureTabVisible(activeTab);
}

/** 'hidden sheet' / 'very hidden sheet' (tab, menu and status labels). @param {SheetMeta} sm */
function hiddenSheetLabel(sm) {
  return sm.state === 'veryHidden' ? 'very hidden sheet' : 'hidden sheet';
}

/** The tab bar is mirrored (right-to-left sheet active, see renderTabs). */
function tabsRtl() {
  return !!G && G.dom.tabBar.dir === 'rtl';
}

/** Scrolls the strip so the tab is fully visible (screen geometry: works in both directions). @param {HTMLElement} tab */
function ensureTabVisible(tab) {
  if (!G) return;
  const strip = G.dom.tabStrip;
  const t = tab.getBoundingClientRect();
  const s = strip.getBoundingClientRect();
  if (t.left < s.left) strip.scrollLeft -= s.left - t.left;
  else if (t.right > s.right) strip.scrollLeft += t.right - s.right;
}

/** @param {number} dir */
function scrollTabs(dir) {
  if (!G) return;
  const strip = G.dom.tabStrip;
  strip.scrollBy({ left: dir * Math.max(80, strip.clientWidth * 0.6), behavior: reduceMotion() ? 'auto' : 'smooth' });
}

/**
 * Animations are off: the OS setting (media query) or VS Code's "Reduce Motion" (workbench.reduceMotion), which
 * reaches the webview only as the body class vscode-reduce-motion.
 */
function reduceMotion() {
  return document.body.classList.contains('vscode-reduce-motion') || window.matchMedia('(prefers-reduced-motion: reduce)').matches;
}

function updateTabArrows() {
  if (!G) return;
  const d = G.dom;
  const strip = d.tabStrip;
  const overflow = strip.scrollWidth > strip.clientWidth + 1;
  d.tabNav.classList.toggle('fv-tab-nav-active', overflow);
  // x = distance scrolled from the far left (scrollLeft runs from 0 to negative values in a right-to-left strip);
  // 1px tolerance at both ends for fractional tab widths.
  const max = strip.scrollWidth - strip.clientWidth;
  const x = tabsRtl() ? strip.scrollLeft + max : strip.scrollLeft;
  d.tabPrev.disabled = !overflow || x <= 1;
  d.tabNext.disabled = !overflow || x >= max - 1;
}

/** Arrow keys move between tabs (roving tabindex). @param {KeyboardEvent} e */
function onTabKeyDown(e) {
  if (!G) return;
  const tabs = /** @type {HTMLElement[]} */ ([...G.dom.tabStrip.querySelectorAll('.fv-tab')]);
  const pos = tabs.indexOf(/** @type {HTMLElement} */ (document.activeElement));
  if (pos < 0) return;
  if (onTabToolKey(e, Number(tabs[pos].dataset.index))) return; // (0.2.2) F2 rename, the tab menu
  let next = -1;
  const rtl = tabsRtl();
  if (e.key === (rtl ? 'ArrowLeft' : 'ArrowRight')) next = Math.min(tabs.length - 1, pos + 1);
  else if (e.key === (rtl ? 'ArrowRight' : 'ArrowLeft')) next = Math.max(0, pos - 1);
  else if (e.key === 'Home') next = 0;
  else if (e.key === 'End') next = tabs.length - 1;
  if (next < 0) return;
  e.preventDefault();
  activateSheet(Number(tabs[next].dataset.index));
  const tab = /** @type {HTMLElement | null} */ (G.dom.tabStrip.querySelector('.fv-tab-active'));
  tab?.focus();
}

/**
 * Menu listing every hidden sheet of the workbook; choosing one shows it read-only as a tab (revealed for viewing, the
 * file is not changed). Sheets already shown say so, and a last item hides them again. Very hidden sheets (Excel's
 * Unhide dialog leaves them out: only VBA shows them) are labelled.
 * @param {boolean} [focusLast] focus the last item (Up key on the button) instead of the first
 */
function toggleHiddenMenu(focusLast = false) {
  if (!G) return;
  if (G.dom.menu) {
    closeMenu();
    return;
  }
  const g = G;
  const hidden = g.meta.sheets.filter((s) => s.state !== 'visible');
  if (!hidden.length) return;
  const items = hidden.map((s) => {
    const shown = g.revealed.has(s.index);
    const very = s.state === 'veryHidden';
    const hint = [very ? 'very hidden' : '', shown ? 'shown' : ''].filter(Boolean).join(' · ');
    return h(
      'button',
      {
        class: 'fv-menu-item',
        type: 'button',
        role: 'menuitem',
        'aria-label': `${s.name}, ${hiddenSheetLabel(s)}${very ? ' (Excel shows it only through VBA)' : ''}${shown ? ', shown' : ''}`,
        title: very ? `${s.name}: very hidden sheet. Excel's Unhide dialog does not list it; only VBA can show it.` : `${s.name}: hidden sheet`,
        onclick: () => {
          closeMenu();
          activateSheet(s.index);
          G?.dom.scroller.focus({ preventScroll: true });
        },
      },
      h('span', { class: 'fv-menu-label' }, s.name),
      hint ? h('span', { class: 'fv-menu-hint' }, hint) : null,
    );
  });
  if (hidden.some((s) => g.revealed.has(s.index))) {
    items.push(
      h('div', { class: 'fv-menu-sep', role: 'separator' }),
      h(
        'button',
        {
          class: 'fv-menu-item',
          type: 'button',
          role: 'menuitem',
          onclick: () => {
            closeMenu();
            hideRevealedSheets();
            G?.dom.scroller.focus({ preventScroll: true });
          },
        },
        h('span', { class: 'fv-menu-label' }, 'Hide the shown sheets again'),
      ),
    );
  }
  // The title repeats the menu's name: hidden from screen readers (a menu holds menu items only).
  const menu = h('div', { class: 'fv-menu', role: 'menu', 'aria-label': `Hidden sheets (${hidden.length})` }, h('div', { class: 'fv-menu-title', 'aria-hidden': 'true' }, 'Hidden sheets'), ...items);
  menu.addEventListener('keydown', (e) => {
    const list = /** @type {HTMLElement[]} */ ([...menu.querySelectorAll('.fv-menu-item')]);
    const pos = list.indexOf(/** @type {HTMLElement} */ (document.activeElement));
    if (e.key === 'Escape' || e.key === 'Tab') {
      // The menu is one stop: Escape and Tab close it and leave the focus on its button.
      e.preventDefault();
      closeMenu();
      G?.dom.hiddenBtn.focus();
    } else if (e.key === 'ArrowDown' || e.key === 'ArrowUp') {
      e.preventDefault();
      list[(pos + (e.key === 'ArrowDown' ? 1 : list.length - 1)) % list.length]?.focus();
    } else if (e.key === 'Home' || e.key === 'End') {
      e.preventDefault();
      list[e.key === 'Home' ? 0 : list.length - 1]?.focus();
    }
  });
  // Focus moving anywhere else (a click, the grid taking focus) closes the menu.
  menu.addEventListener('focusout', (e) => {
    const to = /** @type {Node | null} */ (e.relatedTarget);
    if (G?.dom.menu === menu && !(to && menu.contains(to))) closeMenu();
  });
  G.dom.menu = menu;
  root.appendChild(menu);
  const btn = G.dom.hiddenBtn.getBoundingClientRect();
  const mw = menu.offsetWidth;
  menu.style.left = `${clamp(tabsRtl() ? btn.left : btn.right - mw, 4, Math.max(4, window.innerWidth - mw - 4))}px`;
  menu.style.bottom = `${Math.max(4, window.innerHeight - btn.top + 2)}px`;
  G.dom.hiddenBtn.setAttribute('aria-expanded', 'true');
  const list = menu.querySelectorAll('.fv-menu-item');
  /** @type {HTMLElement | undefined} */ (list[focusLast ? list.length - 1 : 0])?.focus();
}

/**
 * Hides the sheets shown for viewing again (their tabs go). When the active sheet is one of them, the next visible
 * sheet becomes active, else the previous one (Excel's Hide); a workbook without visible sheets keeps its sheet.
 */
function hideRevealedSheets() {
  if (!G) return;
  const sheets = G.meta.sheets;
  const active = G.sheet;
  G.revealed.clear();
  if (sheets[active].state !== 'visible') {
    const next = sheets.find((s) => s.index > active && s.state === 'visible') ?? [...sheets].reverse().find((s) => s.state === 'visible');
    if (next) {
      activateSheet(next.index);
      return;
    }
    G.revealed.add(active);
  }
  renderTabs();
  saveGridState();
}

function closeMenu() {
  if (!G || !G.dom.menu) return;
  // Cleared first: removing the focused menu fires its focusout handler, which must find the menu closed.
  const menu = G.dom.menu;
  G.dom.menu = null;
  G.dom.hiddenBtn.setAttribute('aria-expanded', 'false');
  onToolMenuClosed();
  menu.remove();
}

// ----- SHEET TABS: menu, rename, drag (0.2.2 S5) -----
// The xlsx sheet tab menu (right click, Shift+F10 / the Menu key on a tab): Insert sheet, Rename (inline, F2), Duplicate,
// Delete, Move left / right, Tab colour, Hide, Unhide; a "+" button adds a sheet; a tab can be dragged to a new place.
// Each item sends one intent; a name or colour shows at once and goes back when the host refuses it (sendUiEdit). A move
// is not shown before the host answers (sheet positions key the views and the row cache). Dark launch: every item needs
// its kind in editState.kinds; without any, the browser's (VS Code's) own menu stays. renderTabs waits while a tab is
// renamed or dragged (its elements must stay), then runs once.

/** Kinds of the tab menu. @type {EditKind[]} */
const TAB_KINDS = ['sheetAdd', 'sheetRename', 'sheetDuplicate', 'sheetDelete', 'sheetMove', 'tabColor', 'sheetHide'];

/** @type {{ id: SheetId, index: number, input: HTMLInputElement, tab: HTMLElement, draftSent?: boolean } | null} the tab being renamed */
let tabRename = null;
/** @type {{ index: number, id: SheetId, x: number, moved: boolean, tab: HTMLElement, marker: HTMLElement | null, before: number, stop: () => void } | null} */
let tabDrag = null;
/** renderTabs was asked for while a tab was renamed / dragged. */
let tabsDirty = false;
/** End of the last tab drag: the click that follows it is not a tab switch. */
let tabDragEndAt = 0;

/** @returns {boolean} renderTabs must wait (and runs when the rename / drag ends) */
function tabsBusy() {
  if (!tabRename && !(tabDrag && tabDrag.moved)) return false;
  tabsDirty = true;
  return true;
}

/** The "+" button (shown while the host offers sheetAdd). */
function updateTabTools() {
  const g = G;
  if (!g || !g.dom.tabAdd) return;
  g.dom.tabAdd.hidden = !(xlsxToolsOn() && hasEditKind('sheetAdd'));
  // Screen readers hear the tab menu keys while the menu is offered.
  const keys = xlsxToolsOn() && TAB_KINDS.some(hasEditKind) ? (hasEditKind('sheetRename') ? 'F2 Shift+F10' : 'Shift+F10') : null;
  for (const tab of g.dom.tabStrip.querySelectorAll('.fv-tab')) {
    if (keys) tab.setAttribute('aria-keyshortcuts', keys);
    else tab.removeAttribute('aria-keyshortcuts');
  }
}

/** @param {number} index a sheet position @returns {HTMLElement | null} its tab */
function tabElement(index) {
  return G ? /** @type {HTMLElement | null} */ (G.dom.tabStrip.querySelector(`.fv-tab[data-index="${index}"]`)) : null;
}

/** Right click on a tab: the xlsx tab menu when the host offers sheet kinds, else VS Code's own menu. @param {number} index @param {MouseEvent} e */
function onTabContextMenu(index, e) {
  if (!xlsxToolsOn() || !TAB_KINDS.some(hasEditKind) || tabRename) return;
  e.preventDefault();
  e.stopPropagation();
  openTabMenu(index, e.clientX);
}

/**
 * Keys on a focused tab: F2 renames, Shift+F10 / the Menu key open the tab menu. @param {KeyboardEvent} e @param {number} index
 * @returns {boolean} true when handled
 */
function onTabToolKey(e, index) {
  if (!xlsxToolsOn()) return false;
  if (e.key === 'F2' && !e.shiftKey && !e.ctrlKey && !e.altKey && hasEditKind('sheetRename')) startTabRename(index);
  else if ((e.key === 'ContextMenu' || (e.key === 'F10' && e.shiftKey && !e.ctrlKey && !e.altKey)) && TAB_KINDS.some(hasEditKind)) {
    const tab = tabElement(index);
    if (!tab) return false;
    const r = tab.getBoundingClientRect();
    openTabMenu(index, tabsRtl() ? r.right : r.left);
    ctxKeyAt = Date.now(); // the browser's contextmenu event that follows the Menu key is not ours to show again
  } else return false;
  e.preventDefault();
  e.stopPropagation();
  return true;
}

/** Opens above the tab bar: the tab stays in view. @param {number} index @param {number} x */
function openTabMenu(index, x) {
  const g = G;
  const sm = g?.meta.sheets[index];
  if (!g || !sm || sm.id === undefined) return;
  const id = sm.id;
  const rtl = tabsRtl();
  const above = g.dom.tabBar.getBoundingClientRect().top;
  const back = tabElement(index);
  /** @param {UiMenuItem[]} items @param {string} title */
  const sub = (items, title) => () => showMenu(items, { label: title, title, cls: 'fv-tab-menu', x, above, back });
  const hidden = g.meta.sheets.filter((s) => s.state === 'hidden' && s.id !== undefined);
  /** @param {number} step @returns {number} the next position in that direction with a shown tab (hidden sheets skipped), -1 when none */
  const shownNext = (step) => {
    for (let i = index + step; i >= 0 && i < g.meta.sheets.length; i += step) if (g.meta.sheets[i].state === 'visible' || g.revealed.has(i)) return i;
    return -1;
  };
  // Visual left / right: on a right-to-left tab bar "left" is the later position.
  const left = shownNext(rtl ? 1 : -1);
  const right = shownNext(rtl ? -1 : 1);
  /** @param {number} to @param {string} label @returns {UiMenuItem} */
  const moveItem = (to, label) => ({ icon: label === 'Move left' ? TOOL_ICONS.moveLeft : TOOL_ICONS.moveRight, label, disabled: to < 0 || to >= g.meta.sheets.length, run: () => sendEdit({ kind: 'sheetMove', sheetId: id, index: to }) });
  /** @type {(UiMenuItem | null)[]} */
  const items = [];
  /** @param {(UiMenuItem | null | false)[]} group */
  const add = (group) => {
    const list = /** @type {UiMenuItem[]} */ (group.filter(Boolean));
    if (!list.length) return;
    if (items.length) items.push(null);
    items.push(...list);
  };
  add([
    hasEditKind('sheetAdd') && { icon: TOOL_ICONS.sheetAdd, label: 'Insert sheet', run: () => addNewSheet({ kind: 'sheetAdd', index: index + 1 }) },
    hasEditKind('sheetRename') && { icon: TOOL_ICONS.rename, label: 'Rename', hint: 'F2', run: () => startTabRename(index) },
    hasEditKind('sheetDuplicate') && { icon: TOOL_ICONS.duplicate, label: 'Duplicate', run: () => addNewSheet({ kind: 'sheetDuplicate', sheetId: id }) },
    hasEditKind('sheetDelete') && { icon: TOOL_ICONS.trash, label: 'Delete', run: () => sendEdit({ kind: 'sheetDelete', sheetId: id }) },
  ]);
  add([hasEditKind('sheetMove') && moveItem(left, 'Move left'), hasEditKind('sheetMove') && moveItem(right, 'Move right')]);
  add([
    hasEditKind('tabColor') && {
      icon: TOOL_ICONS.fill,
      label: 'Tab colour',
      sub: true,
      run: sub(
        colorItems('No colour', sm.tabColor, (argb) => setTabColor(id, argb)),
        'Tab colour',
      ),
    },
    hasEditKind('sheetHide') && { icon: ICONS.eyeClosed, label: 'Hide', run: () => sendEdit({ kind: 'sheetHide', sheetId: id, hidden: true }) },
    hasEditKind('sheetHide') &&
      hidden.length > 0 && {
        icon: TOOL_ICONS.eye,
        label: 'Unhide',
        sub: true,
        run: sub(
          hidden.map((s) => ({ label: s.name, run: () => sendEdit({ kind: 'sheetHide', sheetId: /** @type {SheetId} */ (s.id), hidden: false }) })),
          'Unhide',
        ),
      },
  ]);
  if (items.length) showMenu(items, { label: 'Sheet menu', cls: 'fv-tab-menu', x, above, back });
}

/** Tab colour: shown at once, back when the host refuses. @param {SheetId} id @param {string | null} argb */
function setTabColor(id, argb) {
  const sm = G?.meta.sheets[sheetIndexById(id)];
  if (!sm) return;
  const before = sm.tabColor;
  if (argb) sm.tabColor = argbCss(argb);
  else delete sm.tabColor;
  renderTabs();
  sendUiEdit(
    { kind: 'tabColor', sheetId: id, argb },
    [[`color:${id}`, () => (before === undefined ? delete sm.tabColor : (sm.tabColor = before))]],
    renderTabs,
  );
}

/** The host refused a sheet name: the name box opens again with it, unless the user moved on. @param {Extract<EditIntent, { kind: 'sheetRename' }>} it */
function reopenRefusedRename(it) {
  const focus = document.activeElement;
  if (!G || tabRename || (focus && focus !== document.body && !G.dom.tabStrip.contains(focus))) return;
  startTabRename(sheetIndexById(it.sheetId), it.name);
}

/** Inline rename: the tab becomes a text box with the name selected (Excel). @param {number} index @param {string} [text] the text to start with (default: the sheet's name) */
function startTabRename(index, text) {
  const g = G;
  const sm = g?.meta.sheets[index];
  if (!g || !sm || sm.id === undefined || !hasEditKind('sheetRename') || tabRename) return;
  closeMenu();
  renderTabs();
  const tab = tabElement(index);
  if (!tab) return;
  const input = /** @type {HTMLInputElement} */ (h('input', { class: 'fv-tab-rename', type: 'text', value: text ?? sm.name, maxlength: '31', spellcheck: 'false', autocomplete: 'off', 'aria-label': 'Sheet name' }));
  input.style.setProperty('width', `${Math.max(60, tab.offsetWidth)}px`);
  tabRename = { id: sm.id, index, input, tab };
  tab.replaceWith(input);
  input.addEventListener('keydown', (e) => {
    if (e.isComposing) return;
    // Every key belongs to the box: typing is undone by the browser, not by the document (D-026), and no grid key runs.
    e.stopPropagation();
    if (e.key === 'Enter') finishTabRename(true);
    else if (e.key === 'Escape') finishTabRename(false);
    else if ((e.ctrlKey || e.metaKey) && !e.altKey && !e.shiftKey && e.key.toLowerCase() === 's') finishTabRename(true, 'save');
    else return;
    e.preventDefault();
  });
  input.addEventListener('blur', () => finishTabRename(true));
  // Like the cell editor (B5): the typed name marks the tab unsaved, so closing it asks first.
  input.addEventListener('input', () => {
    if (!tabRename || tabRename.draftSent || input.value === sm.name) return;
    tabRename.draftSent = true;
    post({ type: 'draftTyped' });
  });
  input.focus();
  input.select();
}

/** Ends the rename; `commit` sends the new name (shown at once, back on a refusal). @param {boolean} commit @param {'save'} [then] Ctrl+S */
function finishTabRename(commit, then) {
  const r = tabRename;
  if (!r || !G) return;
  tabRename = null;
  const hadFocus = document.activeElement === r.input;
  const sm = G.meta.sheets[sheetIndexById(r.id)];
  const name = r.input.value;
  if (r.input.isConnected) r.input.replaceWith(r.tab);
  if (commit && sm && name !== sm.name) {
    const before = sm.name;
    sm.name = name;
    sendUiEdit({ kind: 'sheetRename', sheetId: r.id, name }, [[`name:${r.id}`, () => (sm.name = before)]], renderTabs, then);
  } else if (then) sendCommand(then);
  tabsDirty = false;
  renderTabs();
  if (hadFocus) (tabElement(sheetIndexById(r.id)) ?? G.dom.scroller).focus({ preventScroll: true });
}

/** Mouse down on a tab: a drag to another place sends sheetMove (a press without a move stays a click). @param {number} index @param {MouseEvent} e */
function onTabMouseDown(index, e) {
  tabDragEndAt = 0; // a new press: its click is a click
  const g = G;
  const sm = g?.meta.sheets[index];
  if (!g || !sm || sm.id === undefined || e.button !== 0 || !xlsxToolsOn() || !hasEditKind('sheetMove') || tabRename) return;
  const tab = /** @type {HTMLElement} */ (e.currentTarget);
  /** @param {MouseEvent} ev */
  const move = (ev) => onTabDragMove(ev);
  const up = () => endTabDrag(true);
  const key = escapeCancels(() => endTabDrag(false));
  window.addEventListener('mousemove', move, true);
  window.addEventListener('mouseup', up, true);
  window.addEventListener('keydown', key, true);
  tabDrag = {
    index,
    id: sm.id,
    x: e.clientX,
    moved: false,
    tab,
    marker: null,
    before: index,
    stop: () => {
      window.removeEventListener('mousemove', move, true);
      window.removeEventListener('mouseup', up, true);
      window.removeEventListener('keydown', key, true);
    },
  };
}

/** @param {MouseEvent} e */
function onTabDragMove(e) {
  const d = tabDrag;
  if (!d || !G) return;
  if (!(e.buttons & 1)) {
    endTabDrag(false);
    return;
  }
  if (!d.moved && Math.abs(e.clientX - d.x) < 5) return;
  d.moved = true;
  d.tab.classList.add('fv-tab-dragging');
  // The drop goes before the first tab whose middle is past the pointer (in reading order), else after the last one.
  const rtl = tabsRtl();
  const tabs = /** @type {HTMLElement[]} */ ([...G.dom.tabStrip.querySelectorAll('.fv-tab')]);
  let edge = 0;
  d.before = G.meta.sheets.length;
  for (const t of tabs) {
    const r = t.getBoundingClientRect();
    if (rtl ? e.clientX > r.left + r.width / 2 : e.clientX < r.left + r.width / 2) {
      d.before = Number(t.dataset.index);
      edge = rtl ? r.right : r.left;
      break;
    }
    edge = rtl ? r.left : r.right;
  }
  if (!d.marker) {
    d.marker = h('div', { class: 'fv-tab-drop', 'aria-hidden': 'true' });
    root.appendChild(d.marker);
  }
  const bar = G.dom.tabStrip.getBoundingClientRect();
  d.marker.style.left = `${Math.round(edge) - 1}px`;
  d.marker.style.top = `${Math.round(bar.top)}px`;
  d.marker.style.height = `${Math.round(bar.height)}px`;
}

/** @param {boolean} drop send the move (false: the button was released elsewhere, cancel) */
function endTabDrag(drop) {
  const d = tabDrag;
  if (!d) return;
  tabDrag = null;
  d.stop();
  d.marker?.remove();
  d.tab.classList.remove('fv-tab-dragging');
  if (!d.moved) return;
  tabDragEndAt = Date.now();
  const to = d.before > d.index ? d.before - 1 : d.before;
  if (drop && to !== d.index) sendEdit({ kind: 'sheetMove', sheetId: d.id, index: to });
  tabsDirty = false;
  renderTabs();
}

/** Ends a rename / drag (view disposed or reloaded): nothing is sent. `keep`: the new meta of this panel's own edit; a rename of a sheet that is in it goes on. @param {WorkbookMeta} [keep] */
function cancelTabTools(keep) {
  const renaming = tabRename;
  if (renaming && !keep?.sheets.some((s) => s.id === renaming.id)) {
    tabRename = null; // first: removing the focused box fires its blur, which must not commit the rename
    renaming.input.remove();
  }
  if (tabDrag) {
    tabDrag.stop();
    tabDrag.marker?.remove();
    tabDrag = null;
  }
  if (!tabRename) tabsDirty = false;
}

// ===== TOOLBAR =====
// (0.2.2 S5) The xlsx formatting toolbar above the formula bar (SPEC-0.2.2 §S5, contract §10): bold / italic / underline,
// font colour, fill, borders, alignment, wrap, number-format presets, merge / unmerge, insert / delete row and column.
// Each control sends ONE intent of sheet.ts `edit intents` (one undo step); the host is the authority, and a refusal is
// shown in the status line (EDITING: onEditResult). Dark launch (SPEC §1.2): a control shows only when editState.kinds
// lists its kind, so nothing shows until the host offers the P4 kinds. Keyboard: one tab stop (roving tabindex), arrows /
// Home / End move, ArrowDown opens a menu button, Escape goes back to the grid; F6 reaches it (focusRegion); Ctrl+B / I / U
// work on the grid. The same small menu (showMenu) serves the toolbar and the sheet tab menu.

/**
 * Is the xlsx structure and formatting UI on? Only when the host offers a kind beyond today's cell kinds (setCells, clear):
 * the P4 kinds come with S4, so until then the toolbar, tab menu, resize, filter, xlsx Find and xlsx menus stay hidden.
 */
function xlsxToolsOn() {
  const s = G?.editState;
  return !!G && G.kind === 'sheet' && G.sheet >= 0 && !!s && s.editable && !!s.kinds && s.kinds.some((k) => k !== 'setCells' && k !== 'clear');
}

/** Colour presets of the font colour, fill and tab colour menus: name, ARGB. Six per row, as the menu shows them. */
const TOOL_COLORS = /** @type {[string, string][]} */ ([
  ['White', 'FFFFFFFF'],
  ['Light gray', 'FFD9D9D9'],
  ['Silver', 'FFBFBFBF'],
  ['Gray', 'FF808080'],
  ['Dark gray', 'FF404040'],
  ['Black', 'FF000000'],
  ['Light red', 'FFF8CBCB'],
  ['Light orange', 'FFFCE4C5'],
  ['Light yellow', 'FFFFF2CC'],
  ['Light green', 'FFD5EBD0'],
  ['Light blue', 'FFD2E4F5'],
  ['Light purple', 'FFE4D7EE'],
  ['Red', 'FFFF0000'],
  ['Orange', 'FFFFC000'],
  ['Yellow', 'FFFFFF00'],
  ['Green', 'FF00B050'],
  ['Blue', 'FF0070C0'],
  ['Purple', 'FF7030A0'],
  ['Dark red', 'FF9C0006'],
  ['Dark orange', 'FFB45F06'],
  ['Dark yellow', 'FF7F6000'],
  ['Dark green', 'FF1E6B34'],
  ['Dark blue', 'FF1F4E79'],
  ['Dark purple', 'FF4B2070'],
]);
const TOOL_COLORS_PER_ROW = 6;

/** Number-format presets: name, OOXML code (already escaped, as StyleDelta.numFmt expects), example. */
const TOOL_NUMBER_FORMATS = /** @type {[string, string, string][]} */ ([
  ['General', 'General', ''],
  ['Number', '0.00', '1234.50'],
  ['Currency', '"$"#,##0.00', '$1,234.50'],
  ['Percentage', '0%', '12%'],
  ['Date', 'm/d/yyyy', '3/14/2026'],
  ['Time', 'h:mm:ss AM/PM', '1:30:00 PM'],
  ['Text', '@', 'As typed'],
]);

/** The kind of a number format, for the button that shows it. @param {string} code */
function numberFormatName(code) {
  const preset = TOOL_NUMBER_FORMATS.find((f) => f[1] === code);
  if (preset) return preset[0];
  if (/[$€£¥₹]/.test(code.replace(/\[\$-[^\]]*\]/g, ''))) return 'Currency';
  const c = code.replace(/"[^"]*"|\\.|[_*].|\[(?!(?:h+|m+|s+)\])[^\]]*\]/gi, ''); // [Red] and [>=100] are not letters of a date; [h] is a time
  return c.includes('%') ? 'Percentage' : /[dy]|mmm/i.test(c) ? 'Date' : /[hs]|\[m/i.test(c) ? 'Time' : /[0#?]/.test(c) ? 'Number' : c.includes('@') ? 'Text' : 'Custom';
}

/** The 16px line icons of the toolbar and the grid menus: one 1.5px stroke, round ends. */
const TOOL_ICONS = (() => {
  /** @param {string} d @param {string} [more] */
  const svg = (d, more = '') => `<svg viewBox="0 0 16 16" width="16" height="16"><path d="${d}" fill="none" stroke="currentColor" stroke-width="1.5"/>${more}</svg>`;
  // the line under "A" and the bucket shows the colour of the active cell (updateToolbar)
  const ink = '<rect class="fv-tb-ink" x="2" y="12.5" width="12" height="3" rx="1.2"/>';
  // the box of a border menu item: a quiet outline, the item's own sides drawn over it
  const box = (/** @type {string} */ d) => `<svg viewBox="0 0 16 16" width="16" height="16"><path d="M2.75 2.75h10.5v10.5H2.75z" fill="none" stroke="currentColor" stroke-opacity=".6" stroke-dasharray="1.5 2"/><path d="${d}" fill="none" stroke="currentColor" stroke-width="1.75"/></svg>`;
  return {
    bold: svg('M4.75 3h3.9a2.4 2.4 0 0 1 0 4.8h-3.9zM4.75 7.8h4.6a2.6 2.6 0 0 1 0 5.2h-4.6z').replace('"1.5"', '"2"'),
    italic: svg('M7 3h5M4 13h5M9.7 3 6.3 13'),
    underline: svg('M4.5 2.5V7a3.5 3.5 0 0 0 7 0V2.5M3.5 13.5h9'),
    fontColor: svg('M4.2 10.2 8 1.8l3.8 8.4M5.5 7.4h5', ink),
    fill: svg('M6.4 1.6l5.8 5.5-4.4 3.5a1 1 0 0 1-1.3-.1L3.2 7.3a1 1 0 0 1 0-1.4l3.9-3.6M3.2 6.6h8.4M14 8.2v1.6', ink.replace('fv-tb-ink', 'fv-tb-ink fv-tb-ink-bg')),
    borders: svg('M2.75 3.75a1 1 0 0 1 1-1h8.5a1 1 0 0 1 1 1v8.5a1 1 0 0 1-1 1h-8.5a1 1 0 0 1-1-1zM8 2.75v10.5M2.75 8h10.5'),
    borderAll: box('M2.75 2.75h10.5v10.5H2.75zM8 2.75v10.5M2.75 8h10.5'),
    borderTop: box('M2.75 2.75h10.5'),
    borderBottom: box('M2.75 13.25h10.5'),
    borderLeft: box('M2.75 2.75v10.5'),
    borderRight: box('M13.25 2.75v10.5'),
    borderNone: box(''),
    alignLeft: svg('M2.5 3.5h11M2.5 6.5h7M2.5 9.5h11M2.5 12.5h7'),
    alignCenter: svg('M2.5 3.5h11M4.5 6.5h7M2.5 9.5h11M4.5 12.5h7'),
    alignRight: svg('M2.5 3.5h11M6.5 6.5h7M2.5 9.5h11M6.5 12.5h7'),
    alignTop: svg('M2.5 2.5h11M8 13.5v-8M5.5 8 8 5.5 10.5 8'),
    alignMiddle: svg('M2.5 8h11M8 1.5v3.7M6.2 3.6 8 5.4l1.8-1.8M8 14.5v-3.7M6.2 12.4 8 10.6l1.8 1.8'),
    alignBottom: svg('M2.5 13.5h11M8 2.5v8M5.5 8 8 10.5 10.5 8'),
    numFmt: svg('M6.2 2.5 4.8 13.5M11.2 2.5 9.8 13.5M2.8 6h10.8M2.4 10h10.8'),
    wrap: svg('M2.5 3.5h11M2.5 8h8.75a2.25 2.25 0 0 1 0 4.5H8.5M10 10.75 8.25 12.5 10 14.25M2.5 12.5h3'),
    merge: svg('M2.5 6V3.5h11V6M2.5 10v2.5h11V10M1.5 8h5M5 6.5 6.5 8 5 9.5M14.5 8h-5M11 6.5 9.5 8l1.5 1.5'),
    unmerge: svg('M2.5 5.5v-2h11v2M2.5 10.5v2h11v-2M8 5.5v5M1.5 8h4M3 6.5 1.5 8 3 9.5M14.5 8h-4M13 6.5 14.5 8 13 9.5'),
    rowAdd: svg('M2.5 9.5h11v4h-11zM8 2v5M5.5 4.5h5'),
    rowAddBelow: svg('M2.5 2.5h11v4h-11zM8 9v5M5.5 11.5h5'),
    rowDel: svg('M2.5 9.5h11v4h-11zM6.2 2.7l3.6 3.6M9.8 2.7 6.2 6.3'),
    colAdd: svg('M9.5 2.5h4v11h-4zM2 8h5M4.5 5.5v5'),
    colAddRight: svg('M2.5 2.5h4v11h-4zM9 8h5M11.5 5.5v5'),
    colDel: svg('M9.5 2.5h4v11h-4zM2.7 6.2l3.6 3.6M6.3 6.2 2.7 9.8'),
    clear: svg('M9.2 2.8l4 4-6 6H4.6L2.3 10.5a1 1 0 0 1 0-1.4l5.5-6.3a1 1 0 0 1 1.4 0zM5.6 5.6l4.6 4.6M7.5 13.5h6'),
    clearFormat: svg('M3.5 3h8M7.5 3 6 11M9.5 9.5l4 4M13.5 9.5l-4 4'),
    clearAll: svg('M4 4l8 8M12 4l-8 8'),
    height: svg('M2.5 2.5h11M2.5 13.5h11M8 5v6M6.4 6.4 8 4.8l1.6 1.6M6.4 9.6 8 11.2l1.6-1.6'),
    width: svg('M2.5 2.5v11M13.5 2.5v11M5 8h6M6.4 6.4 4.8 8l1.6 1.6M9.6 6.4 11.2 8 9.6 9.6'),
    fitHeight: svg('M2.5 8h11M8 1.5v4M6.4 4 8 5.6 9.6 4M8 14.5v-4M6.4 12 8 10.4 9.6 12'),
    fitWidth: svg('M8 2.5v11M1.5 8h4M4 6.4 5.6 8 4 9.6M14.5 8h-4M12 6.4 10.4 8l1.6 1.6'),
    filter: svg('M2.5 3.5h11L9.5 8.4v3.4l-3 1.7V8.4z'),
    filterOff: svg('M2.5 3.5h11L9.5 8.4v.6M6.5 13V8.4l-4-4.9M10 11l3 3M13 11l-3 3'),
    sortUp: svg('M4.5 13V3M2.3 5.2 4.5 3l2.2 2.2M9 3.5h2.5M9 8h4M9 12.5h5.5'),
    sortDown: svg('M4.5 3v10M2.3 10.8 4.5 13l2.2-2.2M9 3.5h5.5M9 8h4M9 12.5h2.5'),
    sheetAdd: svg('M8.5 13.5H4a1 1 0 0 1-1-1v-9a1 1 0 0 1 1-1h8a1 1 0 0 1 1 1V8M12.5 10.5v4M10.5 12.5h4'),
    rename: svg('M10.5 3l2.5 2.5-7.5 7.5H3v-2.5zM8.8 4.7l2.5 2.5'),
    duplicate: svg('M6.5 5.5h6a1 1 0 0 1 1 1v6a1 1 0 0 1-1 1h-6a1 1 0 0 1-1-1v-6a1 1 0 0 1 1-1zM10.5 5.5v-2a1 1 0 0 0-1-1h-6a1 1 0 0 0-1 1v6a1 1 0 0 0 1 1h2'),
    trash: svg('M2.5 4.5h11M6 4.5v-2h4v2M4 4.5l.6 8a1 1 0 0 0 1 1h4.8a1 1 0 0 0 1-1l.6-8M6.8 7.3v3.4M9.2 7.3v3.4'),
    moveLeft: svg('M13 8H3M6.5 4.5 3 8l3.5 3.5'),
    moveRight: svg('M3 8h10M9.5 4.5 13 8l-3.5 3.5'),
    eye: svg('M1.5 8C3 5.4 5.3 4 8 4s5 1.4 6.5 4c-1.5 2.6-3.8 4-6.5 4S3 10.6 1.5 8zM9.8 8a1.8 1.8 0 1 1-3.6 0 1.8 1.8 0 0 1 3.6 0z'),
    more: svg('M3.5 8h.01M8 8h.01M12.5 8h.01').replace('"1.5"', '"2"'),
    check: svg('M3.5 8.5l3 3 6-7'),
    caret: '<svg viewBox="0 0 8 8" width="8" height="8"><path d="M1.5 2.75 4 5.25l2.5-2.5" fill="none" stroke="currentColor" stroke-width="1.25"/></svg>',
  };
})();

/**
 * One toolbar control.
 * @typedef {object} ToolItem
 * @property {string} label   accessible name; the tooltip adds `keys`
 * @property {EditKind} kind  shown only when the host offers this kind
 * @property {string} glyph   SVG markup; '' = the button shows the name of the number format
 * @property {string} [keys]
 * @property {(view: SheetView, btn: HTMLButtonElement) => void} run
 * @property {(st: CellStyle) => boolean} [pressed]  a toggle: its state from the active cell's style
 * @property {boolean} [menu]  opens a menu (aria-haspopup)
 * @property {number} [fold]  a panel too narrow for the toolbar: the lowest number moves to the More menu first (none = stays)
 * @property {(st: CellStyle) => string | undefined} [ink]  the colour of the active cell that the icon shows
 * @property {(view: SheetView) => boolean} [enabled]  else shown with aria-disabled (Unmerge: the selection holds a merge); it keeps its place, so the grid does not move
 */

/** @param {SheetView} view @returns {Range[]} the selected ranges, copied (the intents carry plain ranges) */
function toolRanges(view) {
  return view.sel.ranges.map((rg) => ({ r0: rg.r0, c0: rg.c0, r1: rg.r1, c1: rg.c1 }));
}

/** @param {SheetView} view @returns {CellStyle} the style of the active cell (its merge's top-left cell) */
function activeCellStyle(view) {
  const a = view.sel.active;
  const m = masterOf(view, a.r, a.c);
  const cell = cellAt(view, m.r, m.c);
  return (G && G.styles[cell?.s ?? 0]) || {};
}

/** Sends a style change for the whole selection. @param {SheetView} view @param {StyleDelta} delta */
function sendStyle(view, delta) {
  if (!hasEditKind('style') || view.meta.id === undefined) return;
  sendEdit({ kind: 'style', sheetId: view.meta.id, ranges: toolRanges(view), delta });
}

/** @param {SheetView} view @returns {number} index into meta.merges of a merge the selection overlaps, -1 when none */
function selectionMerge(view) {
  const a = view.sel.active;
  const at = mergeAt(view, a.r, a.c);
  if (at >= 0) return at;
  return view.meta.merges.findIndex((m) => view.sel.ranges.some((rg) => m.r0 <= rg.r1 && m.r1 >= rg.r0 && m.c0 <= rg.c1 && m.c1 >= rg.c0));
}

const UNMERGE_ONE_RANGE_TEXT = 'Select one range to unmerge.';

/** Why the selection cannot be merged ('' = it can): several ranges, one cell, or exactly one merged cell. @param {SheetView} view */
function mergeProblem(view) {
  if (view.sel.ranges.length > 1) return 'Select one range to merge.';
  const rg = view.sel.ranges[0];
  const a = cellArea(view, view.sel.active.r, view.sel.active.c);
  return !rg || (rg.r0 === a.r0 && rg.c0 === a.c0 && rg.r1 === a.r1 && rg.c1 === a.c1) ? 'Select two or more cells to merge.' : '';
}

/** @param {SheetView} view merge the selected range (Excel's Merge Cells) */
function runMerge(view) {
  const rg = view.sel.ranges[view.sel.ranges.length - 1];
  if (!rg || view.meta.id === undefined) return;
  const why = mergeProblem(view);
  if (why) {
    setStatusMessage(why, 'info');
    return;
  }
  runStructureEdit({ kind: 'merge', sheetId: view.meta.id, range: { r0: rg.r0, c0: rg.c0, r1: rg.r1, c1: rg.c1 } });
}

/** @param {SheetView} view unmerge every merge in the selected range, like Excel (the host finds them) */
function runUnmerge(view) {
  if (selectionMerge(view) < 0 || view.meta.id === undefined) return;
  if (view.sel.ranges.length > 1) {
    setStatusMessage(UNMERGE_ONE_RANGE_TEXT, 'info');
    return;
  }
  const rg = view.sel.ranges[0];
  runStructureEdit({ kind: 'unmerge', sheetId: view.meta.id, range: { r0: rg.r0, c0: rg.c0, r1: rg.r1, c1: rg.c1 } });
}

/**
 * Insert / delete rows or columns at the selection, with the counts of the structure menu (the last range, within the
 * used area). @param {SheetView} view @param {'insertRows' | 'deleteRows' | 'insertCols' | 'deleteCols'} kind
 */
function runLineEdit(view, kind) {
  const rg = view.sel.ranges[view.sel.ranges.length - 1];
  if (!rg || view.meta.id === undefined) return;
  const rows = kind === 'insertRows' || kind === 'deleteRows';
  const n = rows ? Math.min(rg.r1, view.meta.rowCount - 1) - rg.r0 + 1 : Math.min(rg.c1, view.meta.colCount - 1) - rg.c0 + 1;
  runStructureEdit({ kind, sheetId: view.meta.id, at: rows ? rg.r0 : rg.c0, count: Math.max(1, n) });
}

/** @param {string} argb @returns {string} '#rrggbb' */
const argbCss = (argb) => `#${argb.slice(2)}`;

/**
 * The items of a colour menu: "none" first, then the presets. @param {string} none @param {string | undefined} current '#rrggbb'
 * @param {(argb: string | null) => void} pick @returns {UiMenuItem[]}
 */
function colorItems(none, current, pick) {
  const now = current?.toUpperCase();
  return [
    { label: none, swatch: '', run: () => pick(null) },
    ...TOOL_COLORS.map(([name, argb]) => ({ label: name, title: name, swatch: argbCss(argb), checked: argbCss(argb) === now, run: () => pick(argb) })),
  ];
}

/**
 * The colour menu of a toolbar button. @param {SheetView} view @param {HTMLButtonElement} btn
 * @param {'fontColor' | 'fill'} prop
 */
function openColorMenu(view, btn, prop) {
  const st = activeCellStyle(view);
  const title = prop === 'fill' ? 'Fill colour' : 'Font colour';
  showMenu(
    colorItems(prop === 'fill' ? 'No fill' : 'Automatic', prop === 'fill' ? st.fill : st.font?.color, (argb) => sendStyle(view, { [prop]: argb })),
    { label: title, title, cls: 'fv-tb-menu', anchor: btn },
  );
}

/** @param {SheetView} view @param {HTMLButtonElement} btn */
function openBorderMenu(view, btn) {
  /** @type {BorderSide} */
  const thin = { style: 'thin' };
  /** @param {'top' | 'bottom' | 'left' | 'right'} side the cells of that edge of each range */
  const edge = (side) => () => {
    if (view.meta.id === undefined || !hasEditKind('style')) return;
    const ranges = toolRanges(view).map((rg) =>
      side === 'top' ? { ...rg, r1: rg.r0 } : side === 'bottom' ? { ...rg, r0: rg.r1 } : side === 'left' ? { ...rg, c1: rg.c0 } : { ...rg, c0: rg.c1 },
    );
    sendEdit({ kind: 'style', sheetId: view.meta.id, ranges, delta: { border: { [side]: thin } } });
  };
  showMenu(
    [
      { icon: TOOL_ICONS.borderAll, label: 'All borders', run: () => sendStyle(view, { border: { top: thin, bottom: thin, left: thin, right: thin } }) },
      { icon: TOOL_ICONS.borderTop, label: 'Top border', run: edge('top') },
      { icon: TOOL_ICONS.borderBottom, label: 'Bottom border', run: edge('bottom') },
      { icon: TOOL_ICONS.borderLeft, label: 'Left border', run: edge('left') },
      { icon: TOOL_ICONS.borderRight, label: 'Right border', run: edge('right') },
      null,
      { icon: TOOL_ICONS.borderNone, label: 'No border', run: () => sendStyle(view, { border: { top: null, bottom: null, left: null, right: null } }) },
    ],
    { label: 'Borders', title: 'Borders', cls: 'fv-tb-menu', anchor: btn },
  );
}

/** @param {SheetView} view @param {HTMLButtonElement} btn */
function openNumberFormatMenu(view, btn) {
  const current = activeCellStyle(view).numFmt || 'General';
  /** @type {(UiMenuItem | null)[]} */
  const items = TOOL_NUMBER_FORMATS.map(([name, code, example]) => ({ label: name, hint: example, checked: current === code, run: () => sendStyle(view, { numFmt: code }) }));
  // a format of the file that is not a preset: shown as the choice of the cell, it changes nothing
  if (!TOOL_NUMBER_FORMATS.some((f) => f[1] === current)) items.push(null, { label: 'Custom', hint: current, title: current, checked: true, run: () => {} });
  showMenu(
    items,
    { label: 'Number format', title: 'Number format', cls: 'fv-tb-menu', anchor: btn },
  );
}

/** The toolbar's controls, in order; `null` starts a new group. @type {(ToolItem | null)[]} */
const TOOL_ITEMS = [
  { label: 'Bold', keys: 'Ctrl+B', kind: 'style', glyph: TOOL_ICONS.bold, pressed: (st) => !!st.font?.bold, run: (v) => sendStyle(v, { bold: !activeCellStyle(v).font?.bold }) },
  { label: 'Italic', keys: 'Ctrl+I', kind: 'style', glyph: TOOL_ICONS.italic, pressed: (st) => !!st.font?.italic, run: (v) => sendStyle(v, { italic: !activeCellStyle(v).font?.italic }) },
  { label: 'Underline', keys: 'Ctrl+U', kind: 'style', glyph: TOOL_ICONS.underline, pressed: (st) => !!st.font?.underline, run: (v) => sendStyle(v, { underline: activeCellStyle(v).font?.underline ? null : 'single' }) },
  { label: 'Font colour', kind: 'style', glyph: TOOL_ICONS.fontColor, menu: true, fold: 8, ink: (st) => st.font?.color, run: (v, b) => openColorMenu(v, b, 'fontColor') },
  { label: 'Fill colour', kind: 'style', glyph: TOOL_ICONS.fill, menu: true, fold: 7, ink: (st) => st.fill, run: (v, b) => openColorMenu(v, b, 'fill') },
  { label: 'Borders', kind: 'style', glyph: TOOL_ICONS.borders, menu: true, fold: 6, run: (v, b) => openBorderMenu(v, b) },
  null,
  ...(/** @type {['left' | 'center' | 'right', string, string][]} */ ([['left', 'Align left', TOOL_ICONS.alignLeft], ['center', 'Center', TOOL_ICONS.alignCenter], ['right', 'Align right', TOOL_ICONS.alignRight]])).map(
    ([value, label, glyph]) =>
      /** @type {ToolItem} */ ({ label, kind: 'style', glyph, fold: 4, pressed: (st) => st.align?.h === value, run: (v) => sendStyle(v, { hAlign: activeCellStyle(v).align?.h === value ? null : value }) }),
  ),
  // Excel's vertical default is bottom: these buttons set a value (no "off" state).
  ...(/** @type {['top' | 'center' | 'bottom', string, string][]} */ ([['top', 'Align top', TOOL_ICONS.alignTop], ['center', 'Align middle', TOOL_ICONS.alignMiddle], ['bottom', 'Align bottom', TOOL_ICONS.alignBottom]])).map(
    ([value, label, glyph]) =>
      /** @type {ToolItem} */ ({ label, kind: 'style', glyph, fold: 3, pressed: (st) => (st.align?.v ?? 'bottom') === (value === 'center' ? 'middle' : value), run: (v) => sendStyle(v, { vAlign: value }) }),
  ),
  { label: 'Wrap text', kind: 'style', glyph: TOOL_ICONS.wrap, fold: 3, pressed: (st) => !!st.align?.wrap, run: (v) => sendStyle(v, { wrap: !activeCellStyle(v).align?.wrap }) },
  null,
  { label: 'Number format', kind: 'style', glyph: '', menu: true, fold: 5, run: (v, b) => openNumberFormatMenu(v, b) },
  null,
  { label: 'Merge cells', kind: 'merge', glyph: TOOL_ICONS.merge, fold: 2, run: (v) => runMerge(v) },
  { label: 'Unmerge cells', kind: 'unmerge', glyph: TOOL_ICONS.unmerge, fold: 2, enabled: (v) => selectionMerge(v) >= 0, run: (v) => runUnmerge(v) },
  null,
  { label: 'Insert row', kind: 'insertRows', glyph: TOOL_ICONS.rowAdd, fold: 1, run: (v) => runLineEdit(v, 'insertRows') },
  { label: 'Delete row', kind: 'deleteRows', glyph: TOOL_ICONS.rowDel, fold: 1, run: (v) => runLineEdit(v, 'deleteRows') },
  { label: 'Insert column', kind: 'insertCols', glyph: TOOL_ICONS.colAdd, fold: 1, run: (v) => runLineEdit(v, 'insertCols') },
  { label: 'Delete column', kind: 'deleteCols', glyph: TOOL_ICONS.colDel, fold: 1, run: (v) => runLineEdit(v, 'deleteCols') },
];

/**
 * Builds the (hidden) toolbar: one `role=group` per group of controls, buttons in TOOL_ITEMS order.
 * @returns {{ bar: HTMLElement, buttons: HTMLButtonElement[], more: HTMLButtonElement }}  buttons[i] belongs to the i-th non-null TOOL_ITEMS entry
 */
function buildToolbar() {
  /** @type {HTMLButtonElement[]} */
  const buttons = [];
  toolsInMore.clear();
  toolbarFit = '';
  /** @type {HTMLElement[]} */
  const groups = [];
  const names = ['Font', 'Alignment', 'Number', 'Merge', 'Rows and columns'];
  let group = h('div', { class: 'fv-tb-group fv-group', role: 'group', 'aria-label': names[0] });
  groups.push(group);
  for (const it of TOOL_ITEMS) {
    if (!it) {
      group = h('div', { class: 'fv-tb-group fv-group', role: 'group', 'aria-label': names[groups.length] ?? null });
      groups.push(group);
      continue;
    }
    const btn = /** @type {HTMLButtonElement} */ (
      h(
        'button',
        {
          class: `fv-tb-btn fv-icon-btn${it.menu ? ' fv-tb-drop' : ''}`,
          type: 'button',
          tabindex: '-1',
          'aria-label': it.label,
          title: it.keys ? `${it.label} (${it.keys})` : it.label,
          'aria-pressed': it.pressed ? 'false' : null,
          'aria-haspopup': it.menu ? 'menu' : null,
          'aria-expanded': it.menu ? 'false' : null,
        },
        it.glyph ? icon(it.glyph) : h('span', { class: 'fv-tb-format', 'aria-hidden': 'true' }),
        it.menu ? icon(TOOL_ICONS.caret, 'fv-icon fv-tb-caret') : null,
      )
    );
    const item = it;
    btn.addEventListener('click', () => {
      if (!G || G.sheet < 0 || btn.getAttribute('aria-disabled') === 'true') return;
      // A second click on an open menu's button closes it (the press outside the menu leaves it open for this).
      if (item.menu && G.dom.menu && toolMenuClosed.owner === btn) {
        closeMenu();
        return;
      }
      item.run(activeView(), btn);
    });
    btn.addEventListener('keydown', (e) => {
      if (item.menu && (e.key === 'ArrowDown' || e.key === 'ArrowUp') && !e.altKey && !e.ctrlKey) {
        e.preventDefault();
        e.stopPropagation();
        if (G && G.sheet >= 0) item.run(activeView(), btn);
      }
    });
    buttons.push(btn);
    group.append(btn);
  }
  const more = /** @type {HTMLButtonElement} */ (
    h(
      'button',
      {
        class: 'fv-tb-more fv-icon-btn',
        type: 'button',
        tabindex: '-1',
        title: 'More tools',
        'aria-label': 'More tools',
        'aria-haspopup': 'menu',
        'aria-expanded': 'false',
        onclick: () => (G?.dom.menu && toolMenuClosed.owner === more ? closeMenu() : openMoreTools()),
        onkeydown: (/** @type {KeyboardEvent} */ e) => {
          if ((e.key !== 'ArrowDown' && e.key !== 'ArrowUp') || e.altKey || e.ctrlKey) return;
          e.preventDefault();
          e.stopPropagation();
          openMoreTools();
        },
      },
      icon(TOOL_ICONS.more),
    )
  );
  const bar = h('div', { class: 'fv-toolbar fv-bar', role: 'toolbar', 'aria-label': 'Formatting', hidden: true }, ...groups, h('div', { class: 'fv-group', hidden: true }, more));
  bar.addEventListener('keydown', onToolbarKeyDown);
  // Roving tabindex: the control that had the focus last is the toolbar's tab stop.
  bar.addEventListener('focusin', (e) => {
    const t = /** @type {HTMLElement} */ (e.target);
    if (!(t instanceof HTMLButtonElement)) return;
    for (const b of [...buttons, more]) b.tabIndex = b === t ? 0 : -1;
  });
  return { bar, buttons, more };
}

/** The controls that are in the More menu now. @type {Set<HTMLButtonElement>} */
const toolsInMore = new Set();
/** What the last fitToolbar was for: the width of the bar and the controls the host offers. */
let toolbarFit = '';

/** Writes only a change: this runs on every move of the active cell. @param {HTMLElement} el @param {boolean} hidden */
function setHidden(el, hidden) {
  if (el.hidden !== hidden) el.hidden = hidden;
}

/**
 * Shows the controls the host offers now, without those in the More menu.
 * @param {boolean} on the toolbar is on @returns {string} '1' (offered) or '0' for each control
 */
function showTools(on) {
  const d = /** @type {GridState} */ (G).dom;
  let i = 0;
  let offered = '';
  for (const it of TOOL_ITEMS) {
    if (!it) continue;
    const btn = d.toolButtons[i++];
    const show = on && hasEditKind(it.kind);
    offered += show ? '1' : '0';
    setHidden(btn, !show || toolsInMore.has(btn));
  }
  for (const grp of d.toolbar.querySelectorAll('.fv-tb-group')) setHidden(/** @type {HTMLElement} */ (grp), ![...grp.children].some((b) => !(/** @type {HTMLElement} */ (b).hidden)));
  setHidden(/** @type {HTMLElement} */ (d.toolMore.parentElement), !toolsInMore.size);
  return offered;
}

/** Moves controls to the More menu until the toolbar fits in one row (measured only when its width or its controls change). @param {string} [offered] from showTools */
function fitToolbar(offered) {
  const d = G?.dom;
  if (!d || d.toolbar.hidden) return;
  offered ??= showTools(true);
  const key = `${G?.viewW} ${offered}`; // no layout read: this runs on every selection change
  if (key === toolbarFit) return;
  toolbarFit = key;
  const focused = document.activeElement;
  toolsInMore.clear();
  showTools(true);
  for (let fold = 1; fold <= 8 && d.toolbar.scrollWidth > d.toolbar.clientWidth; fold++) {
    TOOL_ITEMS.filter((it) => it).forEach((it, i) => it?.fold === fold && offered?.[i] === '1' && toolsInMore.add(d.toolButtons[i]));
    showTools(true);
  }
  // The focused control moved to the menu, or the More button went away: the focus stays in the toolbar.
  if (focused instanceof HTMLElement && d.toolbar.contains(focused) && focused.offsetParent === null) (toolsInMore.size ? d.toolMore : d.toolButtons.find((b) => !b.hidden) ?? d.scroller).focus({ preventScroll: true });
}

/** The More menu: the controls that do not fit in the toolbar, with their names. */
function openMoreTools() {
  const g = G;
  if (!g || g.sheet < 0) return;
  const st = activeCellStyle(activeView());
  /** @type {(UiMenuItem | null)[]} */
  const items = [];
  let i = 0;
  let sep = false;
  for (const it of TOOL_ITEMS) {
    if (!it) {
      sep = items.length > 0;
      continue;
    }
    const btn = g.dom.toolButtons[i++];
    if (!toolsInMore.has(btn)) continue;
    if (sep) items.push(null);
    sep = false;
    items.push({
      icon: it.glyph || TOOL_ICONS.numFmt,
      label: it.label,
      sub: it.menu,
      toggle: it.pressed ? it.pressed(st) : undefined,
      disabled: btn.getAttribute('aria-disabled') === 'true',
      run: () => it.run(activeView(), g.dom.toolMore),
    });
  }
  showMenu(items, { label: 'More tools', cls: 'fv-tb-menu', anchor: g.dom.toolMore });
}

/** The toolbar buttons that are shown now. @returns {HTMLButtonElement[]} */
function shownToolButtons() {
  return G ? [...G.dom.toolButtons, G.dom.toolMore].filter((b) => !b.hidden && !(/** @type {HTMLElement} */ (b.parentElement).hidden)) : [];
}

/** Arrow keys / Home / End move between the controls (mirrored on a right-to-left sheet); Escape goes back to the grid. @param {KeyboardEvent} e */
function onToolbarKeyDown(e) {
  if (!G || e.isComposing) return;
  const list = shownToolButtons();
  const pos = list.indexOf(/** @type {HTMLButtonElement} */ (document.activeElement));
  const rtl = G.dom.toolbar.dir === 'rtl';
  let next = -1;
  if (e.key === 'ArrowRight' || e.key === 'ArrowLeft') next = (pos + ((e.key === 'ArrowRight') !== rtl ? 1 : list.length - 1)) % list.length;
  else if (e.key === 'Home') next = 0;
  else if (e.key === 'End') next = list.length - 1;
  else if (e.key === 'Escape') {
    e.preventDefault();
    e.stopPropagation();
    G.dom.scroller.focus({ preventScroll: true });
    return;
  } else if ((e.ctrlKey || e.metaKey) && !e.altKey && !e.shiftKey && toolbarShortcut(activeView(), e.key.toLowerCase())) {
    e.preventDefault(); // the tooltips promise Ctrl+B / I / U here too
    e.stopPropagation();
    return;
  } else return;
  e.preventDefault();
  e.stopPropagation();
  list[next]?.focus();
}

/**
 * Shows the controls the host offers now (dark launch), their pressed state for the active cell and the mirror of a
 * right-to-left sheet. Called with every formula-bar update (selection, sheet switch, edit state, host rows).
 */
function updateToolbar() {
  const g = G;
  if (!g || !g.dom.toolbar) return;
  const tb = g.dom.toolbar;
  updateTabTools();
  const on = xlsxToolsOn();
  const view = on ? activeView() : null;
  const offered = showTools(on);
  const any = offered.includes('1');
  /** @param {HTMLElement} btn @param {string} name @param {boolean} state */
  const setState = (btn, name, state) => {
    if (btn.getAttribute(name) !== String(state)) btn.setAttribute(name, String(state));
  };
  const st = view ? activeCellStyle(view) : {};
  let i = 0;
  for (const it of TOOL_ITEMS) {
    if (!it) continue;
    const btn = g.dom.toolButtons[i++];
    if (!view || !hasEditKind(it.kind)) continue;
    if (it.enabled) setState(btn, 'aria-disabled', !it.enabled(view));
    if (it.pressed) setState(btn, 'aria-pressed', it.pressed(st));
    if (it.ink) btn.style.setProperty('--fv-tb-ink', it.ink(st) ?? '');
    if (!it.glyph) {
      const name = numberFormatName(st.numFmt || 'General');
      const text = /** @type {HTMLElement} */ (btn.firstElementChild);
      if (text.textContent !== name) {
        text.textContent = name;
        btn.title = `${it.label}: ${name}`;
      }
    }
  }
  const was = !tb.hidden;
  setHidden(tb, !any);
  if (!any) {
    // Editing stopped while the focus was on the toolbar: the grid takes it (never <body>).
    if (was && tb.contains(document.activeElement)) g.dom.scroller.focus({ preventScroll: true });
    return;
  }
  tb.dir = isRtl() ? 'rtl' : 'ltr';
  fitToolbar(offered);
  const shown = shownToolButtons();
  if (!shown.some((b) => b.tabIndex === 0)) shown.forEach((b, k) => (b.tabIndex = k === 0 ? 0 : -1));
}

/** The toolbar's tab stop (F6), or null when the toolbar is hidden. @returns {HTMLElement | null} */
function toolbarFocusTarget() {
  const g = G;
  if (!g || g.dom.toolbar.hidden) return null;
  const shown = shownToolButtons();
  return shown.find((b) => b.tabIndex === 0) ?? shown[0] ?? null;
}

/**
 * Ctrl+B / Ctrl+I / Ctrl+U on the grid: the toolbar's toggles (only while the host offers `style`).
 * @param {SheetView} view @param {string} key @returns {boolean} true when handled
 */
function toolbarShortcut(view, key) {
  if (!xlsxToolsOn() || !hasEditKind('style')) return false;
  const label = key === 'b' ? 'Bold' : key === 'i' ? 'Italic' : key === 'u' ? 'Underline' : '';
  const it = TOOL_ITEMS.find((x) => x && x.label === label);
  if (!it || !G) return false;
  it.run(view, G.dom.toolButtons[0]);
  return true;
}

/** Live status after an accepted xlsx-only edit ('' = nothing to say: the change is visible). @param {EditIntent} it */
function toolDoneText(it) {
  switch (it.kind) {
    case 'merge':
      return 'Merged the cells.';
    case 'unmerge':
      return 'Unmerged the cells.';
    case 'sheetAdd':
      return 'Added a sheet.';
    case 'sheetRename':
      return `Renamed the sheet to “${it.name}”.`;
    case 'sheetDelete':
      return 'Deleted the sheet.';
    case 'sheetDuplicate':
      return 'Duplicated the sheet.';
    case 'sheetMove':
      return 'Moved the sheet.';
    case 'sheetHide':
      return it.hidden ? 'Hid the sheet.' : 'Unhid the sheet.';
    case 'resize': {
      const i = it.index[0];
      const what = it.index.length > 1 ? countOf(it.index.length, it.axis === 'col' ? 'column' : 'row') : it.axis === 'col' ? `Column ${colName(i)}` : `Row ${i + 1}`;
      return `${what}: ${it.size} px.`;
    }
    case 'tabColor':
      return it.argb ? `Tab colour: ${TOOL_COLORS.find(([, argb]) => argb === it.argb)?.[0] ?? 'changed'}.` : 'Tab colour removed.';
    case 'style': {
      // Screen readers do not see the pressed state of the toolbar from the grid.
      const d = it.delta;
      const names = /** @type {const} */ ([['bold', 'Bold'], ['italic', 'Italic'], ['underline', 'Underline'], ['strike', 'Strikethrough'], ['wrap', 'Wrap text']]);
      const one = Object.keys(d).length === 1 ? names.find(([key]) => key in d) : undefined;
      return one ? `${one[1]} ${d[one[0]] ? 'on' : 'off'}.` : 'Format changed.';
    }
    default:
      return '';
  }
}

// ----- TOOLBAR: menus -----

/**
 * One item of a small menu (toolbar menus, sheet tab menu).
 * @typedef {object} UiMenuItem
 * @property {string} label
 * @property {() => void} run
 * @property {string} [icon]    SVG markup before the label
 * @property {string} [swatch]  a colour square ('#rrggbb'; '' = the "none" mark); the label is then the accessible name
 * @property {string} [hint]
 * @property {boolean} [checked]  one of several choices
 * @property {boolean} [toggle]   an on / off item: its state
 * @property {boolean} [disabled]
 * @property {string} [title]
 * @property {boolean} [sub]  opens another menu
 */

/** The toolbar button whose menu is open (aria-expanded). @type {{ owner: HTMLElement | null }} */
const toolMenuClosed = { owner: null };

/**
 * Shows a menu: below `anchor` (a toolbar button) or at a point (`x`, `y`, or `above` a line); the current choice, else the first enabled item, takes the focus.
 * Arrows / Home / End move, the arrow of a `sub` item opens its menu, Escape / Tab close it and give the focus to `back` (default: the anchor, else the grid).
 * Picking an item closes the menu, gives the focus to the grid (unless the item moves it itself) and runs it.
 * @param {(UiMenuItem | null)[]} items  null = separator
 * @param {{ label: string, cls: string, anchor?: HTMLElement, x?: number, y?: number, above?: number, back?: HTMLElement | null, title?: string }} o
 */
function showMenu(items, o) {
  const g = G;
  if (!g) return;
  closeMenu();
  const grid = h('div', { class: 'fv-swatch-grid', role: 'none' });
  const els = items.map((it) => {
    if (!it) return h('div', { class: 'fv-menu-sep', role: 'separator' });
    const on = it.checked ?? it.toggle;
    const el = h(
      'button',
      {
        class: it.disabled ? 'fv-menu-item fv-menu-disabled' : 'fv-menu-item',
        type: 'button',
        role: it.checked !== undefined ? 'menuitemradio' : it.toggle !== undefined ? 'menuitemcheckbox' : 'menuitem',
        'aria-checked': on !== undefined ? String(on) : null,
        'aria-disabled': it.disabled ? 'true' : null,
        'aria-haspopup': it.sub ? 'menu' : null,
        'aria-label': it.swatch !== undefined ? it.label : null,
        title: it.title,
        onclick: () => {
          if (it.disabled) return;
          closeMenu();
          G?.dom.scroller.focus({ preventScroll: true });
          it.run();
        },
      },
      it.icon ? icon(it.icon, 'fv-icon fv-menu-icon') : null,
      it.swatch !== undefined ? h('span', { class: it.swatch ? 'fv-swatch' : 'fv-swatch fv-swatch-none', 'aria-hidden': 'true' }) : null,
      it.swatch ? null : h('span', { class: 'fv-menu-label' }, it.label),
      it.hint ? h('span', { class: 'fv-menu-hint' }, it.hint) : null,
      on && !it.swatch ? icon(TOOL_ICONS.check, 'fv-icon fv-menu-end') : null,
      it.sub ? icon(ICONS.chevronRight, 'fv-icon fv-menu-end fv-menu-sub') : null,
    );
    if (!it.swatch) return el;
    /** @type {HTMLElement} */ (el.firstChild).style.setProperty('--fv-swatch', it.swatch);
    grid.append(el);
    return grid;
  });
  const rtl = isRtl();
  const menu = h('div', { class: `fv-menu ${o.cls}`, role: 'menu', 'aria-label': o.label, dir: rtl ? 'rtl' : 'ltr' }, o.title ? h('div', { class: 'fv-menu-title', 'aria-hidden': 'true' }, o.title) : null, ...els);
  const back = o.back !== undefined ? o.back : o.anchor ?? null;
  menu.addEventListener('focusin', (e) => {
    const t = /** @type {HTMLElement} */ (e.target);
    if (t.classList?.contains('fv-menu-disabled') && t.title) setStatusMessage(t.title, 'info');
  });
  menu.addEventListener('keydown', (e) => {
    const list = /** @type {HTMLElement[]} */ ([...menu.querySelectorAll('.fv-menu-item')]);
    const pos = list.indexOf(/** @type {HTMLElement} */ (document.activeElement));
    if (e.key === 'Escape' || e.key === 'Tab') {
      closeMenu();
      (back && back.isConnected ? back : G?.dom.scroller)?.focus({ preventScroll: true });
    } else if (e.key === 'ArrowDown' || e.key === 'ArrowUp') {
      // The colours are a grid under the "none" item (list[0]): up / down go one row, left / right one colour.
      const down = e.key === 'ArrowDown';
      const to = !grid.contains(document.activeElement) ? pos + (down ? 1 : -1) : down ? pos + TOOL_COLORS_PER_ROW : Math.max(0, pos - TOOL_COLORS_PER_ROW);
      if (list.length) list[to < 0 ? list.length - 1 : to >= list.length ? 0 : to]?.focus();
    } else if ((e.key === 'ArrowLeft' || e.key === 'ArrowRight') && grid.contains(document.activeElement)) {
      list[pos + ((e.key === 'ArrowRight') !== rtl ? 1 : -1)]?.focus();
    } else if (e.key === (rtl ? 'ArrowLeft' : 'ArrowRight') && list[pos]?.hasAttribute('aria-haspopup')) {
      list[pos].click();
    } else if (e.key === 'Home' || e.key === 'End') {
      list[e.key === 'Home' ? 0 : list.length - 1]?.focus();
    } else return;
    e.preventDefault();
    e.stopPropagation();
  });
  menu.addEventListener('focusout', (e) => {
    const to = /** @type {Node | null} */ (e.relatedTarget);
    if (G?.dom.menu === menu && !(to && menu.contains(to))) closeMenu();
  });
  g.dom.menu = menu;
  root.appendChild(menu);
  const mw = menu.offsetWidth;
  const mh = menu.offsetHeight;
  let x = o.x ?? 0;
  let y = o.above !== undefined ? o.above - mh - 4 : o.y ?? 0;
  if (o.anchor) {
    const r = o.anchor.getBoundingClientRect();
    x = rtl ? r.right - mw : r.left;
    y = r.bottom + 6;
    if (o.anchor.hasAttribute('aria-expanded')) {
      o.anchor.setAttribute('aria-expanded', 'true');
      toolMenuClosed.owner = o.anchor;
    }
  }
  menu.style.left = `${clamp(x, 4, Math.max(4, window.innerWidth - mw - 4))}px`;
  menu.style.top = `${clamp(y, 4, Math.max(4, window.innerHeight - mh - 4))}px`;
  const current = menu.querySelector('[role="menuitemradio"][aria-checked="true"]');
  /** @type {HTMLElement | null} */ (current ?? menu.querySelector('.fv-menu-item:not(.fv-menu-disabled)'))?.focus();
}

/** closeMenu's hook: the menu button is collapsed again. */
function onToolMenuClosed() {
  toolMenuClosed.owner?.setAttribute('aria-expanded', 'false');
  toolMenuClosed.owner = null;
}

/** @param {EventTarget | null} target @returns {boolean} the press is on the button of the open menu (its click closes it) */
function isMenuOwner(target) {
  return !!toolMenuClosed.owner && toolMenuClosed.owner.contains(/** @type {Node} */ (target));
}

// ===== FORMULA BAR =====

function buildFormulaBar() {
  const nameBox = /** @type {HTMLInputElement} */ (
    h('input', { class: 'fv-namebox fv-field', type: 'text', spellcheck: 'false', autocomplete: 'off', 'aria-label': 'Name Box', title: 'Name Box: type a reference such as B12, A1:C5 or Sheet2!A1 and press Enter' })
  );
  nameBox.addEventListener('keydown', (e) => {
    if (e.key === 'Enter') {
      e.preventDefault();
      const text = nameBox.value.trim();
      const bang = text.lastIndexOf('!');
      let sheet;
      let ref = text;
      if (bang >= 0) {
        sheet = text.slice(0, bang).replace(/^'(.*)'$/, '$1').replace(/''/g, "'");
        ref = text.slice(bang + 1);
      }
      if (!navigateTo(sheet, ref)) {
        nameBox.classList.add('fv-invalid');
        setTimeout(() => nameBox.classList.remove('fv-invalid'), 600);
        nameBox.select();
      }
    } else if (e.key === 'Escape') {
      e.preventDefault();
      updateFormulaBar();
      G?.dom.scroller.focus({ preventScroll: true });
    }
  });
  nameBox.addEventListener('focus', () => nameBox.select());
  nameBox.addEventListener('blur', () => updateFormulaBar());
  // Formula text box: focusable so keyboard and screen-reader users can read (and select) the whole value;
  // Escape / Enter go back to the grid like Excel; editable when cell is editable.
  const formula = h('div', { class: 'fv-formula fv-field', role: 'textbox', tabindex: '0', 'aria-readonly': 'true', 'aria-label': 'Formula Bar' });
  formula.addEventListener('keydown', onFormulaKeyDown);
  formula.addEventListener('input', onFormulaInput);
  formula.addEventListener('focus', onFormulaFocus);
  formula.addEventListener('blur', onFormulaBlur);
  const findBtn = /** @type {HTMLButtonElement} */ (
    h('button', { class: 'fv-find-open fv-icon-btn', type: 'button', title: 'Find (Ctrl+F)', 'aria-label': 'Find', 'aria-expanded': 'false', hidden: true, onclick: () => (findUi && !findUi.el.hidden ? closeFindBar() : openFindBar(false)) }, icon(PDF_ICONS.search))
  );
  findBtn.addEventListener('keydown', (e) => {
    if (e.key === 'Escape') G?.dom.scroller.focus({ preventScroll: true });
  });
  const bar = h(
    'div',
    { class: 'fv-formula-bar fv-bar' },
    nameBox,
    h('span', { class: 'fv-fx', 'aria-hidden': 'true', title: 'Cell value or formula (read-only)' }, 'fx'),
    formula,
    findBtn,
  );
  return { bar, nameBox, formula, findBtn };
}

/**
 * Name box = address of the selection, formula bar = raw value or =formula of the active cell (editable grid: the text an
 * edit starts with, so `'007` shows its apostrophe; while an edit is open: the edit's text).
 */
function updateFormulaBar() {
  if (!G || G.sheet < 0) return;
  setHidden(G.dom.findBtn, !canFind());
  updateToolbar(); // (0.2.2) pressed states and shown controls follow the active cell and the edit state
  const view = activeView();
  const d = G.dom;
  if (document.activeElement !== d.nameBox) d.nameBox.value = selectionLabel(view);
  const a = view.sel.active;
  const cell = cellAt(view, a.r, a.c);
  const editable = isCellEditable();
  setFormulaEditable(editable);
  const box = G.cellBox && G.cellBox.mode !== 'view' ? G.cellBox : null;
  if (box && document.activeElement === d.formula) return; // the user is typing there
  const text = box ? box.el.value : editable ? editStartText(view, a.r, a.c, cell) : cell === undefined ? '' : rawValue(cell);
  setFormulaText(text, box || editable ? G.kind === 'sheet' && text.startsWith('=') : !!(cell && cell.f));
}

// ===== STATUS BAR =====

/** @param {GridInitMessage} msg */
function buildStatusBar(msg) {
  const info = h('span', { class: 'fv-status-item fv-status-dims' });
  const isReadOnly = msg.editState ? !msg.editState.editable : msg.readOnly !== false;
  const reason = msg.editState?.reason;
  const modeTitle = isReadOnly ? (reason ? `This view is read-only: ${reason}` : 'This view is read-only') : '';
  const mode = h('span', { class: `fv-status-item fv-status-mode${isReadOnly ? ' fv-status-ro' : ''}`, title: modeTitle }, isReadOnly ? 'Read-only' : 'Ready');
  statusWarn = null;
  ownMove = null;
  newSheet = null;
  drawnPoint = false;
  drawnEdits.clear();
  // A click closes a warning shown over the grid (a drag selects its text).
  const closeWide = () => msgEl.classList.contains('fv-status-wide') && !String(getSelection()) && setStatusMessage('', 'info');
  const msgEl = h('span', { class: 'fv-status-item fv-status-msg', role: 'status', 'aria-live': 'polite', onclick: closeWide });
  const filter = h('span', { class: 'fv-status-item fv-status-filter' });
  const stats = h('span', { class: 'fv-status-item fv-status-stats', 'aria-live': 'polite' });
  const zoomLabel = /** @type {HTMLButtonElement} */ (h('button', { class: 'fv-zoom-label', type: 'button', title: 'Reset zoom to the sheet setting', onclick: () => resetZoom() }, '100%'));
  const zoom = h(
    'span',
    { class: 'fv-status-item fv-zoom', role: 'group', 'aria-label': 'Zoom' },
    h('button', { class: 'fv-icon-btn fv-zoom-btn', type: 'button', title: 'Zoom out (Ctrl+Wheel)', 'aria-label': 'Zoom out', onclick: () => G && setZoom(activeView().zoom - 10) }, icon(ICONS.minus)),
    zoomLabel,
    h('button', { class: 'fv-icon-btn fv-zoom-btn', type: 'button', title: 'Zoom in (Ctrl+Wheel)', 'aria-label': 'Zoom in', onclick: () => G && setZoom(activeView().zoom + 10) }, icon(ICONS.plus)),
  );
  const delimiter = msg.kind === 'csv' && msg.delimited ? buildDelimiterStatus(msg.delimited) : null;
  const bar = h('div', { class: 'fv-statusbar' }, mode, info, ...(delimiter ? [delimiter] : []), filter, msgEl, h('span', { class: 'fv-status-spacer' }), stats, zoom);
  return { bar, mode, msg: msgEl, stats, info, filter, zoomLabel };
}

/** Names of the delimiters parseDelimited uses (' ' = runs of spaces). */
const DELIMITER_NAMES = /** @type {Record<string, string>} */ ({ ',': 'Comma', ';': 'Semicolon', '\t': 'Tab', '|': 'Pipe', ' ': 'Spaces' });

/**
 * Delimited text: the format and the delimiter the columns were split on ("CSV · Semicolon"), so a wrong guess (a tie,
 * a .csv that is really tab-separated) can be seen.
 * @param {{ format: string, delimiter: string }} delimited
 */
function buildDelimiterStatus(delimited) {
  const d = delimited.delimiter;
  const name = DELIMITER_NAMES[d] ?? `“${d}”`;
  const shown = d === ' ' ? 'runs of spaces' : d === '\t' ? 'tabs' : `“${d}”`;
  return h(
    'span',
    { class: 'fv-status-item fv-status-delim', title: `${delimited.format.toUpperCase()} file: the columns are split on ${shown} (FileStudio: Change Delimiter to choose another)` },
    `${delimited.format.toUpperCase()} · ${name}`,
  );
}

function updateStatusInfo() {
  if (!G) return;
  const sm = G.meta.sheets[G.sheet];
  const hidden = sm.state !== 'visible' ? ` · ${hiddenSheetLabel(sm)}` : '';
  /** @param {number} n @param {string} word @returns {any[]} the words go in a narrow panel (.fv-dims-word) */
  const count = (n, word) => [formatCount(n), h('span', { class: 'fv-dims-word' }, n === 1 ? ` ${word}` : ` ${word}s`)];
  G.dom.statusInfo.replaceChildren(...count(sm.rowCount, 'row'), ' × ', ...count(sm.colCount, 'column'), hidden);
  G.dom.statusInfo.title = `${sm.name}: ${formatCount(sm.rowCount)} rows × ${formatCount(sm.colCount)} columns in the used range`;
  updateFilterStatus();
}

/** The filtered columns of the active sheet stay in the status bar as long as the filter does. */
function updateFilterStatus() {
  if (!G || G.sheet < 0) return;
  const view = activeView();
  const cols = [...(panelFilters.get(view.meta.id ?? '')?.keys() ?? [])].sort((a, b) => a - b).map(colName);
  const hidden = (view.filterHidden ?? []).reduce((n, [a, b]) => n + Math.max(0, b - a), 0);
  const list = `${cols.slice(0, 3).join(', ')}${cols.length > 3 ? `, +${cols.length - 3} more` : ''}`;
  G.dom.statusFilter.textContent = cols.length ? `Filtered: column${cols.length > 1 ? 's' : ''} ${list}, ${countOf(hidden, 'row')} hidden` : '';
}

function updateZoomLabel() {
  if (!G) return;
  G.dom.zoomLabel.textContent = `${activeView().zoom}%`;
}

function resetZoom() {
  if (!G) return;
  const view = activeView();
  setZoom(clamp(view.meta.zoom || 100, MIN_ZOOM, MAX_ZOOM));
}

/** @type {ReturnType<typeof setTimeout> | undefined} */
let statusMsgTimer;

/** Shortest time a warning is shown. */
const STATUS_WARN_MS = 4000;
/** The warning shown now; `acted`: the user pressed a key or the mouse since. @type {{ at: number, acted: boolean } | null} */
let statusWarn = null;

/**
 * Transient message in the status bar (copy feedback, navigation errors). A warning (why something was not done) stays
 * until the user's next action and at least STATUS_WARN_MS; until that action no 'info' text replaces it (the result of
 * an edit sent before it).
 * @param {string} text @param {'info' | 'warn'} kind @param {number} [ms] an info text: 0 = until replaced @param {string} [title] the tooltip (default: the text)
 */
function setStatusMessage(text, kind, ms = 4000, title = text) {
  if (!G || (kind === 'info' && text && statusWarn && !statusWarn.acted)) return;
  const el = G.dom.statusMsg;
  el.textContent = text;
  el.title = title;
  el.className = `fv-status-item fv-status-msg fv-status-${kind}`;
  statusWarn = kind === 'warn' && text ? { at: Date.now(), acted: false } : null;
  fitStatusMessage();
  clearStatusLater(statusWarn ? 0 : ms);
}

/** After an undo (or a change in another panel) the message of the last action, such as "Bold on.", is not true any more. */
function dropDoneText() {
  if (!statusWarn) setStatusMessage('', 'info');
}

/** @param {number} ms 0 = not */
function clearStatusLater(ms) {
  if (statusMsgTimer !== undefined) clearTimeout(statusMsgTimer);
  statusMsgTimer = ms ? setTimeout(() => setStatusMessage('', 'info'), ms) : undefined;
}

/** A warning that the bar cuts (a narrow panel) is shown in full above the bar and the sheet tabs. */
function fitStatusMessage() {
  const el = G?.dom.statusMsg;
  if (!G || !el) return;
  el.classList.remove('fv-status-wide');
  if (!statusWarn || el.scrollWidth <= el.clientWidth + 1) return;
  el.classList.add('fv-status-wide');
  el.style.bottom = `${G.dom.statusBar.offsetHeight + G.dom.tabBar.offsetHeight}px`; // the sheet tabs stay free
}

/** Any key or mouse press: a warning may go now (Escape: at once, unless it closes a menu). @param {KeyboardEvent | MouseEvent} e */
function onStatusAction(e) {
  const w = statusWarn;
  if (!w || !G) return;
  if (e instanceof KeyboardEvent) {
    if (/^(Shift|Control|Alt|Meta|AltGraph)$/.test(e.key)) return;
    if (e.key === 'Escape' && !document.querySelector('.fv-menu-item')) return setStatusMessage('', 'info');
  } else if (G.dom.statusMsg.contains(/** @type {Node} */ (e.target))) return;
  if (w.acted) return;
  w.acted = true;
  clearStatusLater(Math.max(1, STATUS_WARN_MS - (Date.now() - w.at)));
}

/**
 * Selection statistics being gathered: the getStats requests not answered yet, the sum of the answers so far, how many
 * requests were sent and whether ranges were left out (more hidden-row gaps than the requests carry).
 * @typedef {{ ids: Set<number>, stats: SelectionStats, requests: number, cut: boolean }} StatsRequest
 */

/** Most ranges one getStats request carries (the host reads the first 1,024: MAX_STATS_RANGES in viewerProvider.ts). */
const STATS_MAX_RANGES = 1024;
/** Most getStats requests for one selection; a selection split into more ranges is aggregated only partly. */
const STATS_MAX_REQUESTS = 16;

/**
 * Selection statistics via getStats, debounced. Single cells show nothing (like Excel). Hidden rows (hidden in the
 * file or by a filter) are left out like in Excel's status bar (hidden columns are counted there): the ranges are
 * split around them, over several requests when there are many gaps.
 */
const scheduleStats = debounce(() => {
  if (!G || G.sheet < 0) return;
  const view = activeView();
  const sm = view.meta;
  const sel = view.sel;
  const area = cellArea(view, sel.active.r, sel.active.c);
  const r = sel.ranges[0];
  const single = sel.ranges.length === 1 && r.r0 === area.r0 && r.r1 === area.r1 && r.c0 === area.c0 && r.c1 === area.c1;
  if (single) {
    G.statsReq = null;
    clearStats();
    return;
  }
  /** @type {Range[]} */
  const ranges = [];
  for (const rg of sel.ranges) {
    const r1 = Math.min(rg.r1, sm.rowCount - 1);
    const c1 = Math.min(rg.c1, sm.colCount - 1);
    if (rg.r0 <= r1 && rg.c0 <= c1) ranges.push({ r0: rg.r0, c0: rg.c0, r1, c1 });
  }
  const parts = withoutHiddenRows(hiddenRowsOf(sm), ranges);
  if (!parts.length) {
    G.statsReq = null;
    clearStats();
    return;
  }
  const sent = Math.min(parts.length, STATS_MAX_RANGES * STATS_MAX_REQUESTS);
  /** @type {StatsRequest} */
  const req = { ids: new Set(), stats: { count: 0, numCount: 0, sum: 0 }, requests: 0, cut: sent < parts.length };
  G.statsReq = req;
  G.dom.statusStats.classList.add('fv-pending');
  for (let i = 0; i < sent; i += STATS_MAX_RANGES) {
    const reqId = ++G.statsSeq;
    req.ids.add(reqId);
    req.requests++;
    post({ type: 'getStats', reqId, sheet: view.index, ...idField(view.index), ranges: parts.slice(i, Math.min(sent, i + STATS_MAX_RANGES)) });
  }
}, STATS_DEBOUNCE_MS);

/** Hidden rows of a sheet (the host marks zero-height rows hidden too), ascending. @type {WeakMap<SheetMeta, number[]>} */
const hiddenRowCache = new WeakMap();

/** @param {SheetMeta} sm */
function hiddenRowsOf(sm) {
  let out = hiddenRowCache.get(sm);
  if (!out) {
    out = [];
    for (const key in sm.rows) if (sm.rows[key].hidden === true) out.push(Number(key));
    out.sort((a, b) => a - b);
    hiddenRowCache.set(sm, out);
  }
  return out;
}

/**
 * The ranges without their hidden rows (the same array when none of them holds one), else as disjoint ranges ascending
 * by row: like the host's forEachRangeRow, the rows are cut into bands covered by the same ranges and each band's
 * column spans are merged, so cells of overlapping ranges still count once when the ranges go out in several requests.
 * @param {number[]} hidden ascending @param {Range[]} ranges
 * @returns {Range[]}
 */
function withoutHiddenRows(hidden, ranges) {
  /** Index of the first hidden row at or after row r. */
  const from = (/** @type {number} */ r) => {
    let lo = 0;
    let hi = hidden.length;
    while (lo < hi) {
      const mid = (lo + hi) >> 1;
      if (hidden[mid] < r) lo = mid + 1;
      else hi = mid;
    }
    return lo;
  };
  const holds = (/** @type {Range} */ rg) => {
    const i = from(rg.r0);
    return i < hidden.length && hidden[i] <= rg.r1;
  };
  if (!ranges.some(holds)) return ranges;
  /** @type {Range[]} */
  const out = [];
  const cuts = [...new Set(ranges.flatMap((rg) => [rg.r0, rg.r1 + 1]))].sort((a, b) => a - b);
  for (let k = 0; k + 1 < cuts.length; k++) {
    const top = cuts[k];
    const bottom = cuts[k + 1] - 1;
    /** @type {[number, number][]} */
    const spans = [];
    for (const rg of ranges.filter((g) => g.r0 <= top && g.r1 >= bottom).sort((a, b) => a.c0 - b.c0)) {
      const last = spans[spans.length - 1];
      if (last && rg.c0 <= last[1] + 1) last[1] = Math.max(last[1], rg.c1);
      else spans.push([rg.c0, rg.c1]);
    }
    // Runs of visible rows between the band's hidden rows.
    for (let i = from(top), start = top; start <= bottom; i++) {
      const end = i < hidden.length && hidden[i] <= bottom ? hidden[i] - 1 : bottom;
      if (start <= end) for (const [c0, c1] of spans) out.push({ r0: start, r1: end, c0, c1 });
      start = end + 2;
    }
  }
  return out;
}

/** Empties the selection statistics (no stats for a single cell or an empty selection). */
function clearStats() {
  if (!G) return;
  const el = G.dom.statusStats;
  el.replaceChildren();
  el.classList.remove('fv-stats-partial');
  el.title = '';
}

/** @param {StatsMessage} msg */
function onStats(msg) {
  if (!G) return;
  const probe = rowCache.probes.get(msg.reqId);
  if (probe) {
    rowCache.probes.delete(msg.reqId);
    // A big sheet that cannot be counted: never answer "0 cells" (Ctrl+Arrow would jump to the sheet edge).
    if (msg.stats.unknown) probe.reject(SEARCH_UNKNOWN);
    else probe.resolve(msg.stats.count);
    return;
  }
  const req = G.statsReq;
  if (!req || !req.ids.delete(msg.reqId)) return;
  // The answers of a selection split over several requests add up.
  const s = req.stats;
  const m = msg.stats;
  // Sum / Average / Min / Max in the first numeric cell's format (SelectionStats.text) come formatted from the host for
  // the cells of one request: kept when a single answer holds numbers, else the numbers are shown in our own format.
  if (m.numCount) s.text = s.numCount ? undefined : m.text;
  s.count += m.count;
  s.numCount += m.numCount;
  s.sum += m.sum;
  if (m.errors) s.errors = (s.errors ?? 0) + m.errors;
  if (m.min !== undefined) s.min = s.min === undefined ? m.min : Math.min(s.min, m.min);
  if (m.max !== undefined) s.max = s.max === undefined ? m.max : Math.max(s.max, m.max);
  if (m.partial) (s.partial = true), (s.scanned = (s.scanned ?? 0) + (m.scanned ?? 0));
  if (req.ids.size) return;
  G.statsReq = null;
  if (s.numCount) s.avg = s.sum / s.numCount;
  const el = G.dom.statusStats;
  el.classList.remove('fv-pending');
  // A selection larger than the host's work cap (SelectionStats.partial) or split into more ranges than the requests
  // carry is aggregated only partly: say so.
  const partial = s.partial === true || req.cut;
  const mark = partial ? ' (partial)' : '';
  /** @type {[string, string][]} */
  const items = [];
  if (s.count > 0) items.push([`Count${mark}`, formatCount(s.count)]);
  // Like Excel, a selection with an error value (#DIV/0!, #N/A ...) shows only Count.
  if (s.numCount > 0 && !s.errors) {
    const text = s.text;
    items.push([`Sum${mark}`, text?.sum ?? formatStat(s.sum)]);
    if (s.avg !== undefined) items.push([`Average${mark}`, text?.avg ?? formatStat(s.avg)]);
    if (s.min !== undefined) items.push([`Min${mark}`, text?.min ?? formatStat(s.min)]);
    if (s.max !== undefined) items.push([`Max${mark}`, text?.max ?? formatStat(s.max)]);
  }
  el.classList.toggle('fv-stats-partial', partial);
  el.title = !partial
    ? ''
    : req.requests === 1 && !req.cut
      ? `The selection is too large to aggregate completely: these values cover only its first ${formatCount(s.scanned ?? 0)} cells (row by row).`
      : 'The selection is too large to aggregate completely: these values cover only part of it.';
  el.replaceChildren(...items.map(([label, value]) => h('span', { class: 'fv-stat' }, h('span', { class: 'fv-stat-label' }, `${label}:`), ' ', h('span', { class: 'fv-stat-value' }, value))));
}

/**
 * Status-bar number. Very small and very large magnitudes use Excel's General notation (1E-12, 1E+21): fixed
 * notation would show 0 or a 22-digit number.
 * @param {number} n
 */
function formatStat(n) {
  if (!Number.isFinite(n)) return String(n);
  const a = Math.abs(n);
  if (a !== 0 && (a < 1e-9 || a >= 1e15)) return formatGeneral(n);
  return Number(n.toPrecision(12)).toLocaleString(undefined, { maximumFractionDigits: 10 });
}

/** @param {number} n */
function formatCount(n) {
  return n.toLocaleString();
}

// ===== MARKDOWN =====
// Markdown preview (phase 1 = preview only). The host renders markdown -> HTML (src/renderers/markdown.ts); this
// section sanitizes it into a GitHub-like article and adds the interactive parts:
//   - mermaid diagrams: lazy `import('mermaid')`, rendered when they come near the viewport (IntersectionObserver),
//     one at a time with event-loop yields, SVG cached per source+theme; the theme is derived from the --vscode-*
//     colours and diagrams are re-themed whenever they change; until rendered a diagram is an empty sized placeholder
//   - copy buttons on every `pre > code` block, copying the code exactly as shown (result announced through a polite
//     live region)
//   - task checkboxes -> `toggleTask`, answered by `toggleTaskResult` (serialized: one edit per document version,
//     quick clicks are queued; only the renderer's own checkboxes count)
//   - link routing: `#anchor` scrolls inside the article and moves the focus there, anything else -> `openLink`
//     (the renderer's `data-href` when it belongs to the href); clicks never reach VS Code's own link handler
//   - `markdownUpdate`: the new HTML is parsed into an inert document and diffed block by block (top-level nodes,
//     line-number attributes ignored) against the article on screen; only new/changed blocks are sanitized and
//     built off-DOM, then swapped in (changed on-screen diagrams are rendered before the swap). Unchanged blocks
//     keep their DOM (loaded images, rendered diagrams, open <details>) and get the shifted line numbers. The block
//     at the top of the view stays where it was (no flicker, no jump), and so does the keyboard focus.
//   - very large documents (.md-large) use `content-visibility: auto` blocks so off-screen content costs nothing, and
//     are built progressively: the first screens at once, the rest in idle time (MD_FIRST_PAINT_CHARS).
// Uses the BOOTSTRAP / UTILITIES globals: post, sanitize, h, showError, root, onDispose, disposeView, debounce,
// getStateKey, setStateKey, log, logError, errorDetail.
// Helpers of this section are prefixed `md` (shared with DOCX below); DOCX-only helpers are prefixed `docx`.

// ----- MARKDOWN: TYPES, CONSTANTS & STATE -----

/**
 * @typedef {{ level: number, text: string, slug: string, line: number }} MdTocEntry
 * @typedef {{ type?: string, kind?: string, fileName?: string, html: string, toc?: MdTocEntry[], source?: string,
 *   mode?: string, version: number, readOnly?: boolean, editState?: EditState, blocks?: MdSourceBlock[], eol?: string,
 *   limits?: { wysiwyg: boolean, reason?: string, weight?: number }, resourceBase?: string, startLine?: number,
 *   returnMode?: string, reloaded?: boolean, preview?: MdPreviewSettings }} MdMessage  Fields shared by `init` (kind 'markdown') and
 *   `markdownUpdate` (`readOnly`: the document cannot be edited, task checkboxes are disabled; an update without it
 *   keeps the current state). `startLine` / `returnMode` (0.2.2, init only): the way back from Text edit.
 *   `reloaded` (0.2.2, init only): the page was loaded again because the Edit mode editor did not load.
 * @typedef {{ lineHeight?: number, fontSize?: number, fontFamily?: string, doubleClickToTextEdit?: boolean }} MdPreviewSettings  (0.2.2) settings the Preview follows
 * @typedef {{ key: string, dark: boolean, variables: Record<string, string | boolean> }} MdMermaidTheme
 *   Mermaid 'base' theme whose themeVariables are derived from the VS Code theme's colours (see mdMermaidTheme);
 *   `key` identifies it in the SVG cache and tells when diagrams must be re-themed.
 * @typedef {{ svg?: string, id?: string, error?: string, transient?: boolean }} MdDiagramResult
 *   Rendered diagram (`svg`, its ids prefixed with the render `id`, see mdFreshSvgIds) or the error to show.
 * @typedef {{ line: number, checked: boolean, version: number }} MdToggle
 *   A task toggle: source line, requested state, version of the article it applies to.
 * @typedef {Extract<HostMessage, { type: 'toggleTaskResult' }>} MdToggleResult
 * @typedef {{ anchor: Element | null, offset: number, top: number | null, until: number }} MdScrollKeeper
 *   Scroll position held through late layout changes (images, diagrams) until the user scrolls himself: `anchor`
 *   stays `offset` px below the top of the view; without an anchor, scrollTop stays `top` (null: nothing held). Until
 *   `until` (performance.now()), any size change of the content puts it back too (see mdHoldOnResize).
 * @typedef {{ line: number | null, offset: number, top: number }} MdSavedScroll
 *   Persisted view position: top-level block starting at source `line`, `offset` px from the top of the view.
 */

/**
 * Extra DOMPurify options for preview content: keep every `id`/`name` (GitHub-style `user-content-` prefix) instead
 * of dropping the ones that collide with DOM properties (`#title`, `#images`, ...). Anchor lookup accepts both forms.
 */
const MD_SANITIZE_OPTIONS = { SANITIZE_NAMED_PROPS: true };
const MD_ID_PREFIX = 'user-content-';
/** vscode.setState keys (merged into the shared state object). */
const MD_STATE_SCROLL_KEY = 'markdownScroll';
const DOCX_STATE_SCROLL_KEY = 'docxScrollTop';
const MD_SCROLL_SAVE_MS = 200;
/**
 * How long after a position is set (restore, update, in-page jump) a size change of the content puts it back: blocks of a
 * large document get their real height (content-visibility) only in the frames after they come near the view.
 */
const MD_SCROLL_SETTLE_MS = 1000;
/** On update, how long to wait for changed on-screen diagrams before swapping anyway (they then finish in place). */
const MD_DIAGRAM_SWAP_WAIT_MS = 800;
/** At most this many changed diagrams are rendered before an update is swapped in; the rest render lazily. */
const MD_DIAGRAM_PRERENDER_MAX = 4;
/**
 * Diagrams are rendered lazily, once they come within this distance of the viewport (IntersectionObserver
 * rootMargin, % of the view height): a document with hundreds of diagrams stays responsive.
 */
const MD_DIAGRAM_ROOT_MARGIN = '150% 0px';
/** Placeholder height of a diagram not rendered yet (px): estimate bounds (see mdEstimateDiagramHeight). */
const MD_DIAGRAM_MIN_HEIGHT = 120;
const MD_DIAGRAM_MAX_ESTIMATE = 520;
/**
 * HTML size from which the article uses `content-visibility: auto` blocks (.md-large): layout, paint and the
 * accessibility tree then only cover the blocks near the viewport (a 5 MB article otherwise takes seconds, and
 * tens of seconds with a screen reader attached).
 */
const MD_LARGE_DOCUMENT_CHARS = 300_000;
/**
 * A large document is built progressively: on `init`, blocks worth MD_FIRST_PAINT_CHARS of HTML (several screens,
 * counted from the restored position) are sanitized and shown at once; the others follow in document order in idle
 * time (requestIdleCallback; while the view is busy, a MD_DEFERRED_BUSY_SLICE_MS slice every MD_DEFERRED_TIMEOUT_MS),
 * about MD_DEFERRED_CHUNK_CHARS of HTML per sanitize call. Every block is still sanitized before it is inserted, and
 * find-in-page sees the text as it arrives.
 */
const MD_FIRST_PAINT_CHARS = 100_000;
const MD_DEFERRED_CHUNK_CHARS = 25_000;
const MD_DEFERRED_MIN_IDLE_MS = 8;
const MD_DEFERRED_TIMEOUT_MS = 50;
const MD_DEFERRED_BUSY_SLICE_MS = 16;
/**
 * Line-number attributes; ignored when comparing blocks (an edit above shifts every line number below it). Only
 * removed inside start tags (MD_START_TAG_RE): the same text in the content (prose, code) is content.
 */
const MD_LINE_ATTRS_RE = / data-(?:source-)?line="[^"]*"/g;
/**
 * A start tag of serialized HTML (outerHTML) up to its last attribute: the serializer writes every attribute as
 * ` name="value"` with `"` escaped, and text never contains a raw `<` (raw-text elements such as <script> and
 * <style> are removed by the sanitizer anyway).
 */
const MD_START_TAG_RE = /<[a-zA-Z][^\s/>]*(?: [^\s"'>/=]+="[^"]*")*/g;
const MD_LINE_SELECTOR = '[data-source-line],[data-line]';
const MD_COPY_FEEDBACK_MS = 1500;
/** A toggleTask the host has not answered (toggleTaskResult) after this long is given up (the checkbox reverts). */
const MD_TOGGLE_TIMEOUT_MS = 5000;
const MD_MERMAID_CACHE_MAX = 64;

const mdState = {
  /** Scroll container (`.md-view`); null until the first init. @type {HTMLElement | null} */
  view: null,
  /** Article on screen (patched in place by updates). @type {HTMLElement | null} */
  article: null,
  /** Detached holder of an update's new blocks while their diagrams render (not yet inserted). @type {HTMLElement | null} */
  pending: null,
  /** Polite live region of the view (copy feedback for screen readers). @type {HTMLElement | null} */
  status: null,
  /** Blocks of a large document not built yet (see MD_FIRST_PAINT_CHARS); null when the article is complete. */
  deferred: /** @type {MdDeferredBlocks | null} */ (null),
  fileName: '',
  mode: /** @type {MdMode} */ ('preview'),
  source: '',
  /** HTML of the latest requested render (identical updates skip the DOM work). */
  html: '',
  /** @type {MdTocEntry[]} */
  toc: [],
  /** Latest TextDocument.version received from the host. */
  version: 0,
  /** The document is read-only (a git: version, a file VS Code shows read-only): task checkboxes are disabled. */
  readOnly: false,
  /** Why editing is off (editState.reason), shown as the tooltip of disabled task checkboxes; '' = plain read-only. */
  readOnlyReason: '',
  /** Bumped on every render; async work belonging to an older render is dropped. */
  generation: 0,
  /** Mermaid theme of the diagrams on screen (set by every render). @type {MdMermaidTheme} */
  theme: { key: '', dark: false, variables: {} },
  /** @type {MdScrollKeeper} */
  scroll: { anchor: null, offset: 0, top: null, until: 0 },
  /** Watches the diagrams of the current article; renders them when they get near the viewport. */
  diagramObserver: /** @type {IntersectionObserver | null} */ (null),
  /** Measures rendered diagrams (placeholder height of their next render). */
  diagramSizes: /** @type {ResizeObserver | null} */ (null),
  /** Finds the tables at the top of the view: only their headers move (see mdWatchHeads). */
  tablesNear: /** @type {IntersectionObserver | null} */ (null),
  /** Diagrams of the current article that are within MD_DIAGRAM_ROOT_MARGIN of the viewport. @type {Set<Element>} */
  nearby: new Set(),
};

/**
 * The article is a sequence of blocks: one per top-level node of the rendered HTML. `sig` is the raw markup of that
 * node with the line-number attributes removed (an edit above shifts every line number below it); `nodes` are the
 * sanitized, interactive DOM nodes that show it (usually one; none when sanitizing removed everything).
 * @typedef {{ sig: string, nodes: Node[] }} MdBlock
 * @typedef {{ node: Node, markup: string, sig: string }} MdRawBlock
 *   Top-level node of a fresh (unsanitized, inert) render: `markup` is its serialized HTML ('' for whitespace).
 * @typedef {{ raws: MdRawBlock[], blocks: MdBlock[], next: number, handle: number }} MdDeferredBlocks
 *   The tail of a large document still to be built: `blocks[i]` (already in mdBlocks, no nodes yet) shows `raws[i]`;
 *   `next` is the first one not built, `handle` the scheduled idle callback.
 * @typedef {{ order: ({ old: MdBlock, raw: MdRawBlock } | { raw: MdRawBlock })[], removed: MdBlock[], start: number, end: number }} MdBlockPlan
 *   Result of diffing the blocks on screen against a fresh render: `order` is the new block sequence (an `old`
 *   block reused for an identical node, else the `raw` block to materialize), `removed` the old blocks that go,
 *   [start, end) the changed range of the old block list.
 */

/** Blocks of the article on screen, in order (mdState.article's children are their nodes). @type {MdBlock[]} */
let mdBlocks = [];

// ----- MARKDOWN: VIEW (init / update) -----

/**
 * `init` for kind 'markdown': builds the preview from scratch (also used to recover when an update arrives while
 * no preview is on screen, e.g. after an error page).
 * @param {MdMessage} msg
 */
function showMarkdown(msg) {
  try {
    mdResetTasks();
    mdAcceptEditing(msg);
    const mode = mdStartMode(msg.mode);
    const view = h('div', {
      class: 'md-view',
      tabindex: '-1', // focusable so keyboard scrolling works right away
      role: 'document',
      'aria-label': msg.fileName || null,
      dataset: { mode },
      onclick: mdOnClick,
      onauxclick: mdOnClick,
      ondblclick: mdOnDoubleClick,
      onkeydown: mdDiagramOnKeyDown,
      onfocusin: mdDiagramOnFocusIn,
      onpointerdown: mdDiagramOnPointerDown,
      onchange: mdOnChange,
      onsubmit: mdPreventDefault, // raw-HTML forms must never navigate the webview
    });

    const status = h('div', { class: 'fv-sr-only', role: 'status', 'aria-live': 'polite' });
    view.append(status);
    mdWatchImages(view);
    mdWatchLinks(view);
    mdWatchHeads(view);
    for (const type of ['pointerover', 'focusin']) view.addEventListener(type, mdOfferCodeWrap);

    mdState.view = view;
    mdState.article = null;
    mdState.pending = null;
    mdState.status = status;
    mdState.fileName = msg.fileName || '';
    mdState.mode = mode;
    mdState.generation++;
    mdMermaid.current = null; // the theme may have changed while no preview was watching it
    mdState.theme = mdMermaidTheme();
    mdState.scroll = mdCreateScrollKeeper(view, () => mdSaveScroll(view));
    mdAcceptMessage(msg);
    mdObserveTheme();
    mdObserveDiagrams(view);
    onDispose(mdDispose);

    const html = typeof msg.html === 'string' ? msg.html : '';
    mdState.html = html;
    const large = html.length > MD_LARGE_DOCUMENT_CHARS;
    // (0.2.2) The way back from Text edit starts at the text editor's line; a position this webview saved itself wins.
    const startLine = typeof msg.startLine === 'number' && Number.isInteger(msg.startLine) && msg.startLine >= 0 ? msg.startLine : null;
    mdx.reloaded = msg.reloaded === true;
    mdx.reloading = false;
    const own = mdx.reloaded && startLine !== null ? null : mdReadSavedScroll();
    const saved = own ?? (startLine === null ? null : { line: startLine, offset: 0, top: 0 });
    mdx.startLine = !own && mode === 'wysiwyg' ? startLine : null;
    const raws = mdParseBlocks(html);
    // Large documents: the first blocks now (through the restored position), the rest progressively (MD_FIRST_PAINT_CHARS).
    const eager = large ? mdEagerBlockCount(raws, saved) : raws.length;
    const blocks = mdMaterializeBlocks(raws.slice(0, eager), mdState.theme, null);
    const deferred = raws.slice(eager).map((raw) => ({ sig: raw.sig, nodes: /** @type {Node[]} */ ([]) }));
    const placeholder = deferred.length ? null : mdEmptyPlaceholder(blocks);
    if (placeholder) blocks.push(placeholder);
    const article = h('article', {
      class: large ? 'md-article md-large' : 'md-article',
      dataset: { version: String(mdState.version) },
    });
    for (const block of blocks) article.append(...block.nodes);
    view.append(article);
    mdState.article = article;
    mdBlocks = [...blocks, ...deferred];
    root.replaceChildren(mdBuildFrame(view));
    mdApplyFont();
    mdZoomInit();
    listen(window, 'keydown', mdPreviewOnKeyDown, true);
    listen(window, 'keydown', mdJumpOnKeyDown, true);
    listen(window, 'resize', mdShowStatus);

    mdHoldOnResize(view, article, mdState.scroll);
    mdRestoreScroll(view, article, saved);
    mdWatchDiagrams([article], []);
    mdTasksAfterRender(article);
    if (deferred.length) mdStartDeferredBlocks(raws.slice(eager), deferred);
    keepScrollerFocus(view);
    view.focus({ preventScroll: true });
    mdFrameStart(msg);
  } catch (err) {
    mdFail(err, 'Could not display the Markdown preview.', true);
  }
}

/** View disposal (new `init`, error page): stop async work and observers that belong to the old view. */
function mdDispose() {
  mdDiagramCloseFull();
  mdImageCloseMenu();
  mdFrameDispose();
  mdState.generation++; // drops updates still waiting for diagrams
  mdCancelDeferredBlocks();
  mdState.view = null;
  mdState.article = null;
  mdState.pending = null;
  mdState.status = null;
  mdState.tablesNear = null;
  mdState.nearby.clear();
  mdBlocks = [];
  mdResetTasks();
}

/**
 * `markdownUpdate`: show the new content, keep the scroll position.
 * @param {MdMessage} msg
 */
function updateMarkdown(msg) {
  if (!mdState.view || !mdState.view.isConnected || !mdState.article) {
    // No preview on screen (e.g. the error page): rebuild it like an `init` would, disposing the current view first.
    disposeView();
    showMarkdown({
      ...msg,
      type: 'init',
      kind: 'markdown',
      fileName: msg.fileName || mdState.fileName,
      mode: msg.mode || mdState.mode,
      readOnly: typeof msg.readOnly === 'boolean' ? msg.readOnly : mdState.readOnly,
    });
    return;
  }
  try {
    const html = typeof msg.html === 'string' ? msg.html : '';
    // (0.2.2) The same source: a setting changed. The blocks are the same ones, only drawn in another way.
    const sameSource = !mdState.pending && msg.source === mdState.source;
    mdAcceptMessage(msg);
    if (mdFrameOnUpdate(msg)) return; // WYSIWYG / frame (P6)
    if (html === mdState.html) {
      // Same output (the change did not affect the rendering): only the document version moved on. A pending
      // update for this html stamps the latest version itself when it lands.
      if (!mdState.pending) {
        mdState.article.dataset.version = String(mdState.version);
        mdTasksAfterRender(mdState.article);
      }
      return;
    }
    mdState.html = html;
    mdPatchArticle(html, sameSource)
      .then(mdPreviewToStartLine)
      .then(mdTocCurrentSoon)
      .catch((err) => mdFail(err, 'Could not update the Markdown preview.', true));
  } catch (err) {
    mdFail(err, 'Could not update the Markdown preview.', true);
  }
}

/**
 * Records the per-message fields (version, toc, source, read-only) of an init/update.
 * @param {MdMessage} msg
 */
function mdAcceptMessage(msg) {
  mdAcceptEditing(msg);
  const why = msg.editState && typeof msg.editState === 'object' && msg.editState.editable === false ? msg.editState.reason : undefined;
  if (typeof why === 'string' || msg.type === 'init' || typeof msg.readOnly === 'boolean') mdState.readOnlyReason = typeof why === 'string' && why ? why : '';
  if (msg.type === 'init') mdState.readOnly = msg.readOnly === true;
  else if (typeof msg.readOnly === 'boolean') mdState.readOnly = msg.readOnly;
  mdState.version = Number.isFinite(msg.version) ? msg.version : mdState.version;
  mdState.toc = Array.isArray(msg.toc) ? msg.toc : [];
  const source = typeof msg.source === 'string' ? msg.source : '';
  mdJumpsMove(mdState.source, source);
  mdState.source = source;
  mdApplyPreview(msg.preview);
}

/**
 * (0.2.2) The settings of the preview (an init / update, or `previewSettings` in Edit): the view on screen keeps its place.
 * @param {MdPreviewSettings | undefined} preview
 */
function mdApplyPreview(preview) {
  const { view, article } = mdState;
  const old = mdx.preview;
  mdx.preview = preview && typeof preview === 'object' ? preview : {};
  const { lineHeight, fontSize, fontFamily } = mdx.preview;
  const newFont = fontSize !== old.fontSize || fontFamily !== old.fontFamily;
  const place = view && article && !view.hidden && (newFont || lineHeight !== old.lineHeight) ? mdTakePlace(view, article) : null;
  const putEditor = newFont ? mdwTakePlace() : null;
  view?.classList.toggle('md-line-height', typeof lineHeight === 'number');
  view?.style.setProperty('--md-line-height', typeof lineHeight === 'number' ? String(lineHeight) : '');
  mdApplyFont();
  if (view && article) mdPutPlace(view, article, place);
  putEditor?.();
}

/** `previewSettings` (Edit only). @param {Extract<HostMessage, { type: 'previewSettings' }>} msg */
function mdOnPreviewSettings(msg) {
  if (currentKind() === 'markdown' && mdFrame) mdApplyPreview(msg.preview);
}

/** (0.2.2) markdown.preview.fontSize and fontFamily: the frame hands them to Preview and Edit (viewer.css, SHARED LOOK). */
function mdApplyFont() {
  const style = mdFrame?.app.style;
  const { fontSize, fontFamily } = mdx.preview;
  // setProperty ignores a text with other CSS in it (`x; color: red`): without the removal the old value would stay.
  for (const [name, value] of [['size', typeof fontSize === 'number' ? `${fontSize}px` : ''], ['family', typeof fontFamily === 'string' ? fontFamily : '']]) {
    style?.removeProperty(`--vscode-markdown-font-${name}`);
    style?.setProperty(`--vscode-markdown-font-${name}`, value);
  }
}

// ----- MARKDOWN: BLOCKS -----

/**
 * Parses rendered HTML into an inert document (no script runs, no resource loads) and returns its top-level
 * element and text nodes, the units the preview is built, diffed and patched in, each serialized once.
 * @param {string} html
 * @returns {MdRawBlock[]}
 */
function mdParseBlocks(html) {
  // A leading <body> keeps leading <style>/<meta>/... in the body, like DOMPurify's own parse.
  const doc = new DOMParser().parseFromString('<!DOCTYPE html><body>' + html, 'text/html');
  /** @type {MdRawBlock[]} */
  const raws = [];
  doc.body.childNodes.forEach((node) => {
    if (node instanceof Element) {
      const markup = node.outerHTML;
      raws.push({ node, markup, sig: mdBlockSignature(markup) });
    } else if (node.nodeType === Node.TEXT_NODE) {
      const text = node.textContent || '';
      raws.push({ node, markup: text.trim() ? escapeHtml(text) : '', sig: '#text:' + text });
    }
  });
  return raws;
}

/**
 * Block signature: its markup without the line-number attributes of its tags.
 * @param {string} markup outerHTML of a top-level node
 */
function mdBlockSignature(markup) {
  return markup.replace(MD_START_TAG_RE, (tag) => (tag.includes(' data-') ? tag.replace(MD_LINE_ATTRS_RE, '') : tag));
}

/**
 * Sanitizes raw blocks into DOM nodes with their interactive parts (task checkboxes, copy buttons, diagrams from
 * the cache). All blocks go through ONE sanitize call (per-call setup is expensive), each wrapped in a marker
 * <div data-md-block="i"> that is unwrapped afterwards, so every block knows exactly which nodes show it.
 * Built off-DOM, in a holder appended to `staging` when given (diagrams being rendered there still count as live,
 * see mdIsLiveDiagram).
 * @param {MdRawBlock[]} raws
 * @param {MdMermaidTheme} theme
 * @param {HTMLElement | null} staging
 * @returns {MdBlock[]}
 */
function mdMaterializeBlocks(raws, theme, staging) {
  /** @type {MdBlock[]} */
  const blocks = raws.map((raw) => ({ sig: raw.sig, nodes: [] }));
  /** @type {string[]} */
  const markup = [];
  raws.forEach((raw, i) => {
    if (raw.markup) markup.push(`<div data-md-block="${i}">${raw.markup}</div>`);
    else blocks[i].nodes.push(document.createTextNode(raw.node.textContent || '')); // whitespace: inert
  });
  if (!markup.length) return blocks;
  const holder = document.createElement('div');
  if (staging) staging.append(holder);
  holder.innerHTML = sanitize(markup.join(''), MD_SANITIZE_OPTIONS);
  mdHardenCodeBlocks(holder);
  mdAddCopyButtons(holder);
  mdSetTasksReadOnly(holder);
  mdAddImageStops(holder);
  mdWatchMissingImages(holder);
  mdMarkHeads(holder);
  for (const div of mdCollectDiagrams(holder)) mdShowCachedDiagram(div, theme);
  for (const wrapper of Array.from(holder.children)) {
    const block = blocks[Number(wrapper.getAttribute('data-md-block'))];
    if (block) block.nodes = Array.from(wrapper.childNodes);
  }
  return blocks;
}

/**
 * The "empty document" placeholder block when no block shows anything, else null.
 * @param {MdBlock[]} blocks
 * @returns {MdBlock | null}
 */
function mdEmptyPlaceholder(blocks) {
  const visible = blocks.some((block) =>
    block.nodes.some((node) => node instanceof Element || (node.textContent || '').trim() !== ''),
  );
  return visible ? null : { sig: '#placeholder', nodes: [h('p', { class: 'md-empty' }, 'This document is empty.')] };
}

/**
 * How many leading blocks of a large document `init` builds at once: those through the block a persisted position
 * restores to, then MD_FIRST_PAINT_CHARS of HTML more (all of them for a pixel-only position).
 * @param {MdRawBlock[]} raws
 * @param {MdSavedScroll | null} saved
 */
function mdEagerBlockCount(raws, saved) {
  let i = 0;
  if (saved && saved.line === null && saved.top > 0) return raws.length;
  if (saved && saved.line !== null) {
    for (; i < raws.length; i++) {
      const node = raws[i].node;
      const line = node instanceof Element ? mdBlockLine(node) : null;
      if (line !== null && line > saved.line) break;
    }
  }
  for (let chars = 0; i < raws.length && chars < MD_FIRST_PAINT_CHARS; i++) chars += raws[i].markup.length;
  return i;
}

/**
 * Builds the rest of a large document in idle time, chunk by chunk in document order (appended to the article).
 * @param {MdRawBlock[]} raws
 * @param {MdBlock[]} blocks their (empty) blocks, already in mdBlocks
 */
function mdStartDeferredBlocks(raws, blocks) {
  /** @type {MdDeferredBlocks} */
  const deferred = { raws, blocks, next: 0, handle: 0 };
  mdState.deferred = deferred;
  /** @param {IdleDeadline} deadline */
  const step = (deadline) => {
    if (mdState.deferred !== deferred) return;
    // Idle: as long as the browser has idle time left; busy (the timeout fired): a short slice of work anyway.
    const busyEnd = performance.now() + MD_DEFERRED_BUSY_SLICE_MS;
    const more = () => (deadline.didTimeout ? performance.now() < busyEnd : deadline.timeRemaining() > MD_DEFERRED_MIN_IDLE_MS);
    try {
      do mdBuildDeferredChunk(deferred, MD_DEFERRED_CHUNK_CHARS);
      while (deferred.next < raws.length && more());
    } catch (err) {
      mdState.deferred = null;
      mdFail(err, 'Could not display the Markdown preview.', true);
      return;
    }
    if (deferred.next < raws.length) deferred.handle = requestIdleCallback(step, { timeout: MD_DEFERRED_TIMEOUT_MS });
    else mdState.deferred = null;
  };
  deferred.handle = requestIdleCallback(step, { timeout: MD_DEFERRED_TIMEOUT_MS });
}

/**
 * Builds whatever is still deferred, now: before an update is diffed against the blocks, before an in-page link looks
 * for its target.
 */
function mdFinishDeferredBlocks() {
  const deferred = mdState.deferred;
  if (!deferred) return;
  cancelIdleCallback(deferred.handle);
  mdState.deferred = null;
  mdBuildDeferredChunk(deferred, Infinity);
}

function mdCancelDeferredBlocks() {
  if (mdState.deferred) cancelIdleCallback(mdState.deferred.handle);
  mdState.deferred = null;
}

/**
 * Sanitizes and appends the next deferred blocks (at least one, about `maxChars` of HTML).
 * @param {MdDeferredBlocks} deferred
 * @param {number} maxChars
 */
function mdBuildDeferredChunk(deferred, maxChars) {
  const article = mdState.article;
  if (!article) return;
  const start = deferred.next;
  let end = start;
  for (let chars = 0; end < deferred.raws.length && (end === start || chars < maxChars); end++) chars += deferred.raws[end].markup.length;
  const built = mdMaterializeBlocks(deferred.raws.slice(start, end), mdState.theme, null);
  /** @type {Node[]} */
  const nodes = [];
  built.forEach((block, k) => {
    deferred.blocks[start + k].nodes = block.nodes;
    nodes.push(...block.nodes);
  });
  article.append(...nodes);
  deferred.next = end;
  mdWatchDiagrams(nodes, []);
  if (end >= deferred.raws.length) {
    const placeholder = mdEmptyPlaceholder(mdBlocks); // everything sanitized away
    if (placeholder) {
      mdBlocks.push(placeholder);
      article.append(...placeholder.nodes);
    }
  }
}

/**
 * Elements carrying line-number attributes, in document order (including `node` itself).
 * @param {Node} node
 * @returns {Element[]}
 */
function mdLineTargets(node) {
  if (!(node instanceof Element)) return [];
  const targets = Array.from(node.querySelectorAll(MD_LINE_SELECTOR));
  if (node.matches(MD_LINE_SELECTOR)) targets.unshift(node);
  return targets;
}

/**
 * A reused block has the same markup as the fresh render, but its source lines may have moved (also inside it,
 * e.g. a blank line added between two paragraphs of a list item): every `data-source-line` / `data-line` value
 * is copied over when the update lands (task checkboxes post them back to the host).
 * @param {MdBlock} block
 * @param {Node} raw
 * @returns {(() => void) | null} applies the new line numbers; null when the block's structure does not line up
 *   with the raw node (then it is rebuilt)
 */
function mdLineSync(block, raw) {
  const sources = mdLineTargets(raw);
  const targets = block.nodes.flatMap(mdLineTargets);
  if (sources.length !== targets.length) return null;
  return () => {
    for (let i = 0; i < targets.length; i++) {
      for (const name of ['data-source-line', 'data-line']) {
        const value = sources[i].getAttribute(name);
        if (value === null) targets[i].removeAttribute(name);
        else if (targets[i].getAttribute(name) !== value) targets[i].setAttribute(name, value);
      }
    }
  };
}

// ----- MARKDOWN: UPDATE (block patching) -----

/**
 * Applies a new render to the article on screen: identical blocks keep their DOM, the others are sanitized and
 * materialized off-DOM and swapped in. Changed diagrams near the viewport get up to MD_DIAGRAM_SWAP_WAIT_MS to
 * render first, so the page does not jump twice. The block at the top of the view stays where it was.
 * @param {string} html
 * @param {boolean} sameSource only the settings of the preview changed (0.2.2)
 */
async function mdPatchArticle(html, sameSource) {
  const view = mdState.view;
  const article = mdState.article;
  if (!view || !article) return;
  const generation = ++mdState.generation;
  const theme = mdMermaidTheme();
  mdState.theme = theme;

  const raws = mdParseBlocks(html);
  let plan = mdDiffBlocks(mdBlocks, raws);
  // A large document still being built (mdStartDeferredBlocks): the blocks not built yet are the tail of mdBlocks. An
  // edit above them leaves them deferred (they are built from the new render later); one reaching into them builds
  // the rest of the document first.
  let deferred = mdState.deferred;
  if (deferred && plan.end > mdBlocks.length - (deferred.raws.length - deferred.next)) {
    mdFinishDeferredBlocks();
    deferred = null;
    plan = mdDiffBlocks(mdBlocks, raws);
  }
  const unbuilt = new Set(deferred ? deferred.blocks.slice(deferred.next) : []);
  const builtAtPlan = deferred ? deferred.next : 0;

  // Reused blocks take the new line numbers when the update lands; new blocks are built off-DOM, in a staging element.
  /** @type {(MdBlock | null)[]} */
  const slots = [];
  /** @type {(() => void)[]} */
  const lineSyncs = [];
  /** @type {MdRawBlock[]} */
  const toBuild = [];
  /** @type {number[]} */
  const buildSlots = [];
  const removed = plan.removed.slice();
  for (const entry of plan.order) {
    if ('old' in entry && unbuilt.has(entry.old)) {
      slots.push(entry.old); // not built yet: stays deferred
      continue;
    }
    const sync = 'old' in entry ? mdLineSync(entry.old, entry.raw.node) : null;
    if ('old' in entry && sync) {
      slots.push(entry.old);
      lineSyncs.push(sync);
      continue;
    }
    if ('old' in entry) removed.push(entry.old); // structure did not line up: rebuild it
    buildSlots.push(slots.length);
    toBuild.push(entry.raw);
    slots.push(null);
  }
  const staging = h('div');
  const built = mdMaterializeBlocks(toBuild, theme, staging);
  buildSlots.forEach((slot, i) => (slots[slot] = built[i]));
  const next = /** @type {MdBlock[]} */ (slots);
  const added = new Set(built);
  const placeholder = unbuilt.size ? null : mdEmptyPlaceholder(next);
  if (placeholder) {
    next.push(placeholder);
    added.add(placeholder);
  }

  const waiting = mdChangedDiagramsOnScreen(view, plan, staging);
  if (waiting.length) {
    mdState.pending = staging;
    await Promise.race([Promise.all(waiting.map((div) => mdRenderDiagram(div, theme))), mdDelay(MD_DIAGRAM_SWAP_WAIT_MS)]);
    if (generation !== mdState.generation || view !== mdState.view) return; // superseded by a newer render / view
  }

  // Swap: remember which surviving block is at the top of the view and where keyboard focus is, patch, put the block
  // back where it was and the focus on the element that replaced the focused one.
  const surviving = new Set(next.filter((block) => !added.has(block)).flatMap((block) => block.nodes));
  const anchor = mdPickScrollAnchor(view, article, (el) => surviving.has(el));
  const place = sameSource ? mdTakePlace(view, article) : null;
  const focus = mdCaptureFocus(article, plan, next);
  const box = view.getBoundingClientRect();
  const replaced = removed.filter(({ nodes: [el] }) => el instanceof Element && el.getBoundingClientRect().top < box.bottom && el.getBoundingClientRect().bottom > box.top);
  const inView = replaced.map((block) => mdBlocks.indexOf(block));
  const removedNodes = removed.flatMap((block) => block.nodes);
  mdDiagramKeepHeights(removedNodes, Array.from(added, (block) => block.nodes).flat());
  mdKeepCodeWrap(removedNodes, Array.from(added, (block) => block.nodes).flat());
  for (const node of removedNodes) node.parentNode?.removeChild(node);
  let cursor = article.firstChild;
  for (const node of next.flatMap((block) => block.nodes)) {
    if (node === cursor) cursor = cursor.nextSibling;
    else article.insertBefore(node, cursor);
  }
  for (const sync of lineSyncs) sync();
  mdBlocks = next;
  if (deferred) {
    // The deferred tail now builds from the new render (shifted line numbers). Blocks of it built from the old render
    // while this update waited for its diagrams take the new line numbers like any reused block.
    const tailBlocks = next.slice(next.length - unbuilt.size);
    const tailRaws = raws.slice(raws.length - unbuilt.size);
    const stillDeferred = mdState.deferred === deferred;
    const builtSince = stillDeferred ? deferred.next - builtAtPlan : unbuilt.size;
    for (let i = 0; i < builtSince; i++) {
      const sync = mdLineSync(tailBlocks[i], tailRaws[i].node);
      if (sync) sync();
    }
    if (stillDeferred) Object.assign(deferred, { raws: tailRaws, blocks: tailBlocks, next: builtSince });
  }
  article.classList.toggle('md-large', html.length > MD_LARGE_DOCUMENT_CHARS);
  article.dataset.version = String(mdState.version); // the latest version that rendered to this html
  mdState.pending = null;

  // Large document: what comes in place of a block on screen has its real height now, not a picture later.
  for (const i of inView) if (next[i] && added.has(next[i])) for (const node of next[i].nodes) mdLayOutBlock(article, node);
  if (!mdPutPlace(view, article, place)) mdKeepScroll(view, mdState.scroll, anchor ? anchor.anchor : null, anchor ? anchor.offset : 0, null);
  mdPlaceNewHeads(view, added);
  mdRestoreFocus(focus, view);
  mdWatchDiagrams(Array.from(added, (block) => block.nodes).flat(), removedNodes);
  mdTasksAfterRender(article);
  if (mdMermaidTheme().key !== theme.key) mdRethemeDiagrams(); // theme changed while this update was waiting
}

/**
 * @typedef {{ el: Element, target: MdBlock | null, selector: string, nth: number, wrap: boolean }} MdFocusMemo
 *   Keyboard focus inside a block an update replaces: the `nth` element matching `selector` of that block, to be
 *   focused in `target` (the block that takes its place) once the update is on screen. `wrap`: the wrap button beside it.
 */

/**
 * Before an update is swapped in: where keyboard focus is, when the block holding it is about to be replaced (e.g. a
 * task toggled with Space re-renders its list). Without this the focus falls back to <body>, and the next Tab / Space
 * starts over at the top of the list: a keyboard user would toggle the wrong task.
 * @param {HTMLElement} article
 * @param {MdBlockPlan} plan
 * @param {MdBlock[]} next new block list (`plan.order` order; a placeholder may follow)
 * @returns {MdFocusMemo | null}
 */
function mdCaptureFocus(article, plan, next) {
  const active = document.activeElement;
  if (!active || !article.contains(active)) return null;
  const index = mdBlocks.findIndex((block) => block.nodes.some((node) => node.contains(active)));
  if (index < 0 || next.includes(mdBlocks[index])) return null; // kept as it is: so is the focus
  const block = mdBlocks[index];
  // Its replacement: the block rebuilt in its place, else the new block at the same index of the changed range.
  let slot = plan.order.findIndex((entry) => 'old' in entry && entry.old === block);
  if (slot < 0) {
    const newEnd = plan.order.length - (mdBlocks.length - plan.end);
    slot = newEnd > plan.start ? clamp(index, plan.start, newEnd - 1) : -1;
  }
  // Wrap buttons do not count, a new code block has none: the focus on one is kept as its Copy button.
  const wraps = mdWrapBlocks.get(active);
  const el = (wraps && wraps.querySelector('.md-copy-button')) ?? active;
  const selector =
    el instanceof HTMLInputElement ? `input[type="${CSS.escape(el.type)}"]` : el.localName === 'button' ? 'button:not(.md-wrap-button)' : el.localName;
  return { el: active, target: slot >= 0 ? next[slot] : null, selector, nth: mdBlockElements(block, selector).indexOf(el), wrap: !!wraps };
}

/**
 * After the swap: focuses the counterpart of the element that had focus (same kind, same position in its block), or
 * the view when there is none. Does nothing when focus is still (or again) somewhere else.
 * @param {MdFocusMemo | null} memo
 * @param {HTMLElement} view
 */
function mdRestoreFocus(memo, view) {
  if (!memo || memo.el.isConnected) return;
  const active = document.activeElement;
  if (active && active !== document.body) return;
  const candidates = memo.target ? mdBlockElements(memo.target, memo.selector) : [];
  let el = memo.nth >= 0 ? candidates[Math.min(memo.nth, candidates.length - 1)] : undefined;
  const code = memo.wrap && el ? el.closest('.md-code-block') : null;
  if (memo.wrap) {
    if (code && mdCodeBlocks.has(code)) mdSetCodeWrapButton(code, true);
    el = code?.querySelector('.md-wrap-button') ?? undefined; // never Copy: the next Space would replace the clipboard
  }
  if (el instanceof HTMLElement || el instanceof SVGElement) el.focus({ preventScroll: true });
  if (document.activeElement !== el) view.focus({ preventScroll: true }); // no counterpart, or not focusable
}

/**
 * Elements of a block matching `selector`, in document order.
 * @param {MdBlock} block
 * @param {string} selector
 * @returns {Element[]}
 */
function mdBlockElements(block, selector) {
  return block.nodes.flatMap((node) =>
    node instanceof Element ? [...(node.matches(selector) ? [node] : []), ...Array.from(node.querySelectorAll(selector))] : [],
  );
}

/**
 * Diffs the blocks on screen against the raw nodes of a fresh render (by signature): common prefix and suffix are
 * reused as they are; inside the changed middle, identical blocks are matched greedily in order (so an untouched
 * block between two edits is reused too).
 * @param {MdBlock[]} oldBlocks
 * @param {MdRawBlock[]} raws
 * @returns {MdBlockPlan}
 */
function mdDiffBlocks(oldBlocks, raws) {
  let start = 0;
  const max = Math.min(oldBlocks.length, raws.length);
  while (start < max && oldBlocks[start].sig === raws[start].sig) start++;
  let oldEnd = oldBlocks.length;
  let newEnd = raws.length;
  while (oldEnd > start && newEnd > start && oldBlocks[oldEnd - 1].sig === raws[newEnd - 1].sig) {
    oldEnd--;
    newEnd--;
  }

  /** @type {MdBlockPlan['order']} */
  const order = [];
  for (let i = 0; i < start; i++) order.push({ old: oldBlocks[i], raw: raws[i] });
  /** @type {Map<string, { list: number[], next: number }>} old middle blocks by signature, in increasing order */
  const candidates = new Map();
  for (let i = start; i < oldEnd; i++) {
    const entry = candidates.get(oldBlocks[i].sig);
    if (entry) entry.list.push(i);
    else candidates.set(oldBlocks[i].sig, { list: [i], next: 0 });
  }
  const reused = new Set();
  let last = start - 1;
  for (let k = start; k < newEnd; k++) {
    const entry = candidates.get(raws[k].sig);
    if (entry) while (entry.next < entry.list.length && entry.list[entry.next] <= last) entry.next++;
    const i = entry && entry.next < entry.list.length ? entry.list[entry.next++] : undefined;
    if (i === undefined) {
      order.push({ raw: raws[k] });
      continue;
    }
    reused.add(i);
    last = i;
    order.push({ old: oldBlocks[i], raw: raws[k] });
  }
  for (let k = newEnd; k < raws.length; k++) order.push({ old: oldBlocks[oldEnd + (k - newEnd)], raw: raws[k] });
  const removed = oldBlocks.slice(start, oldEnd).filter((_, j) => !reused.has(start + j));
  return { order, removed, start, end: oldEnd };
}

/**
 * New diagrams of an update (not in the cache) when the changed region is on or near the screen: they are
 * rendered before the swap (at most MD_DIAGRAM_PRERENDER_MAX; the rest render lazily).
 * @param {HTMLElement} view
 * @param {MdBlockPlan} plan
 * @param {HTMLElement} staging
 * @returns {HTMLElement[]}
 */
function mdChangedDiagramsOnScreen(view, plan, staging) {
  const fresh = Array.from(staging.querySelectorAll('.mermaid.md-mermaid-pending')).map(
    (el) => /** @type {HTMLElement} */ (el),
  );
  if (!fresh.length) return [];
  // Changed region of the old article: elements of blocks [start, end), or the boundary at `start`.
  const firstEl = mdNearestElement(plan.start, 1) || mdNearestElement(plan.start - 1, -1);
  const lastEl = mdNearestElement(plan.end - 1, -1) || firstEl;
  if (!firstEl || !lastEl) return fresh.slice(0, MD_DIAGRAM_PRERENDER_MAX);
  const viewRect = view.getBoundingClientRect();
  const margin = view.clientHeight * 1.5;
  const a = firstEl.getBoundingClientRect();
  const b = lastEl.getBoundingClientRect();
  const near = Math.max(a.bottom, b.bottom) >= viewRect.top - margin && Math.min(a.top, b.top) <= viewRect.bottom + margin;
  return near ? fresh.slice(0, MD_DIAGRAM_PRERENDER_MAX) : [];
}

/**
 * First element node of the blocks on screen, scanning from block `index` in `step` direction.
 * @param {number} index
 * @param {1 | -1} step
 * @returns {Element | null}
 */
function mdNearestElement(index, step) {
  for (let i = index; i >= 0 && i < mdBlocks.length; i += step) {
    const nodes = mdBlocks[i].nodes;
    for (let j = step > 0 ? 0 : nodes.length - 1; j >= 0 && j < nodes.length; j += step) {
      const node = nodes[j];
      if (node instanceof Element) return node;
    }
  }
  return null;
}

// ----- MARKDOWN: SCROLL -----

/**
 * Holds a scroll position through late layout changes and persists the position (debounced, flushed when the view
 * is disposed or the webview document unloads: reload, editor moved to another window). The held position is dropped
 * as soon as the user scrolls himself.
 * @param {HTMLElement} view
 * @param {() => void} saveState
 * @returns {MdScrollKeeper}
 */
function mdCreateScrollKeeper(view, saveState) {
  /** @type {MdScrollKeeper} */
  const keeper = { anchor: null, offset: 0, top: null, until: 0 };
  const release = () => {
    keeper.anchor = null;
    keeper.top = null;
  };
  for (const type of ['wheel', 'touchstart', 'pointerdown', 'keydown']) {
    view.addEventListener(type, release, { passive: true });
  }
  const save = debounce(() => {
    try {
      if (view.isConnected) saveState();
    } catch {
      // View state is a convenience only.
    }
  }, MD_SCROLL_SAVE_MS);
  view.addEventListener('scroll', () => save(), { passive: true });
  onDispose(() => save.flush());
  listen(window, 'pagehide', () => save.flush());
  // Images that finish loading late change the height of the content above: put the held position back.
  view.addEventListener('load', () => mdHoldScroll(view, keeper), true);
  return keeper;
}

/**
 * Holds a new position (`anchor` at `offset` px below the top of the view, or scrollTop `top` without an anchor) and
 * applies it now.
 * @param {HTMLElement} view
 * @param {MdScrollKeeper} keeper
 * @param {Element | null} anchor
 * @param {number} offset
 * @param {number | null} top
 */
function mdKeepScroll(view, keeper, anchor, offset, top) {
  keeper.anchor = anchor;
  keeper.offset = offset;
  keeper.top = anchor ? null : top;
  keeper.until = performance.now() + MD_SCROLL_SETTLE_MS;
  mdHoldScroll(view, keeper);
}

/**
 * Puts a held position back when the content changes size within MD_SCROLL_SETTLE_MS of being set. In a large document
 * the blocks are laid out with an estimated height (content-visibility: auto) until they come near the view; when they
 * get their real height, the held block would otherwise move away (a reload restored the view sections away from where
 * the user was, a jump landed lower than the scroll padding).
 * @param {HTMLElement} view
 * @param {Element} content the article / page (its height changes with any block's)
 * @param {MdScrollKeeper} keeper
 */
function mdHoldOnResize(view, content, keeper) {
  const observer = new ResizeObserver(() => {
    if (performance.now() <= keeper.until) mdHoldScroll(view, keeper);
  });
  observer.observe(content);
  onDispose(() => observer.disconnect());
}

/**
 * Re-applies the held scroll position, if any.
 * @param {HTMLElement} view
 * @param {MdScrollKeeper} keeper
 */
function mdHoldScroll(view, keeper) {
  if (!view.isConnected) return;
  if (keeper.anchor && keeper.anchor.isConnected) {
    const delta = keeper.anchor.getBoundingClientRect().top - view.getBoundingClientRect().top - keeper.offset;
    if (Math.abs(delta) >= 0.5) view.scrollTop += delta;
  } else if (keeper.top !== null) {
    view.scrollTop = keeper.top;
  }
}

/**
 * Index of the first element in `blocks` whose bottom edge is below the top of the view (binary search; blocks
 * are in document order). `blocks.length` when everything is above.
 * @param {HTMLElement} view
 * @param {Element[]} blocks
 */
function mdFirstVisibleBlock(view, blocks) {
  const top = view.getBoundingClientRect().top;
  let lo = 0;
  let hi = blocks.length;
  while (lo < hi) {
    const mid = (lo + hi) >> 1;
    if (blocks[mid].getBoundingClientRect().bottom <= top) lo = mid + 1;
    else hi = mid;
  }
  return lo;
}

/**
 * Before an update: the block to keep in place. The block at the top of the view if it survives the update, else
 * the nearest surviving block above it (the edited content then grows downwards), else below it. Nothing at the
 * very top of the document (new content inserted at the top stays visible).
 * @param {HTMLElement} view
 * @param {HTMLElement} article
 * @param {(el: Element) => boolean} survives
 * @returns {{ anchor: Element, offset: number } | null}
 */
function mdPickScrollAnchor(view, article, survives) {
  if (view.scrollTop <= 0) return null;
  const blocks = Array.from(article.children);
  if (!blocks.length) return null;
  const first = Math.min(mdFirstVisibleBlock(view, blocks), blocks.length - 1);
  let index = -1;
  for (let i = first; i >= 0 && index < 0; i--) if (survives(blocks[i])) index = i;
  for (let i = first + 1; i < blocks.length && index < 0; i++) if (survives(blocks[i])) index = i;
  if (index < 0) return null;
  const anchor = blocks[index];
  return { anchor, offset: anchor.getBoundingClientRect().top - view.getBoundingClientRect().top };
}

/** The parts of a list, table or quote that grow on their own (not the text in a table cell or a diagram). */
const MD_ROWS = 'li, tr, pre, :is(p, h1, h2, h3, h4, h5, h6):not(td *, th *, svg *)';

/**
 * (0.2.2) Index in `block.querySelectorAll(MD_ROWS)` of the last row that starts at or above `top`; -1 = none. The rows of a
 * tall block do not all grow alike, so the place in the block is kept by its row (not a table header that moves with the view).
 * @param {Element} block
 * @param {number} top
 */
function mdRowAt(block, top) {
  const rows = block.querySelectorAll(MD_ROWS);
  for (let i = rows.length - 1; i >= 0; i--) {
    if (rows[i].getBoundingClientRect().top <= top && rows[i].checkVisibility() && !rows[i].closest('.md-head-moves > thead')) return i;
  }
  return -1;
}

/**
 * Where a block or row must start (px from the top of the view) after its height changed: its part above the view grows with it.
 * @param {number} offset the start before the change
 * @param {number} height the height before the change
 * @param {number} now the height after it
 */
function mdGrownOffset(offset, height, now) {
  const above = clamp(-offset, 0, height);
  return height > 0 ? offset + above - (above * now) / height : offset;
}

/**
 * (0.2.2) The reading place before the same blocks are drawn in another way (page zoom, a setting of the preview), for
 * mdPutPlace. Null at the very top.
 * @param {HTMLElement} view
 * @param {HTMLElement} article
 */
function mdTakePlace(view, article) {
  const at = mdPickScrollAnchor(view, article, () => true);
  if (!at) return null;
  const blocks = Array.from(article.children);
  const top = view.getBoundingClientRect().top;
  const row = mdRowAt(at.anchor, top);
  const rect = (at.anchor.querySelectorAll(MD_ROWS)[row] ?? at.anchor).getBoundingClientRect();
  return { index: blocks.indexOf(at.anchor), row, count: blocks.length, offset: rect.top - top, height: rect.height };
}

/**
 * Puts the view back on the block of mdTakePlace. False when there is none, or the blocks are not the same ones.
 * @param {HTMLElement} view
 * @param {HTMLElement} article
 * @param {ReturnType<typeof mdTakePlace>} place
 */
function mdPutPlace(view, article, place) {
  if (!place || article.children.length !== place.count) return false;
  const block = article.children[place.index];
  mdLayOutBlock(article, block);
  const row = block.querySelectorAll(MD_ROWS)[place.row] ?? block;
  mdKeepScroll(view, mdState.scroll, row, mdGrownOffset(place.offset, place.height, row.getBoundingClientRect().height), null);
  return true;
}

/**
 * Large document: lays a block out for real now, not with the content-visibility estimate.
 * @param {HTMLElement} article
 * @param {Node | null} block
 */
function mdLayOutBlock(article, block) {
  if (!(block instanceof HTMLElement) || !article.classList.contains('md-large')) return;
  block.style.contentVisibility = 'visible';
  window.setTimeout(() => block.style.removeProperty('content-visibility'), MD_SCROLL_SETTLE_MS);
}

/**
 * Source line of a top-level block (its own `data-source-line`, else its first descendant's).
 * @param {Element} block
 * @returns {number | null}
 */
function mdBlockLine(block) {
  const el = block.hasAttribute('data-source-line') ? block : block.querySelector('[data-source-line]');
  const line = el ? Number(el.getAttribute('data-source-line')) : NaN;
  return Number.isInteger(line) && line >= 0 ? line : null;
}

/**
 * Persists the view position as "block at source line N, offset px from the top" (survives edits and reloads
 * better than a pixel offset, and works with content-visibility estimates). The block is the first one that starts
 * inside the view (it is laid out at once when the position is restored), else the one the view starts in.
 * @param {HTMLElement} view
 */
function mdSaveScroll(view) {
  const article = mdState.article;
  if (!article || view !== mdState.view) return;
  const { line, offset, top } = mdReadingPlace(view, article);
  setStateKey(MD_STATE_SCROLL_KEY, { line, offset, top });
}

/**
 * The position mdSaveScroll keeps, and its block.
 * @param {HTMLElement} view
 * @param {HTMLElement} article
 */
function mdReadingPlace(view, article) {
  const blocks = Array.from(article.children);
  const viewRect = view.getBoundingClientRect();
  /** @type {MdSavedScroll & { block: Element | null }} */
  const saved = { line: null, offset: 0, top: Math.round(view.scrollTop), block: null };
  const first = Math.min(mdFirstVisibleBlock(view, blocks), blocks.length - 1);
  /** @param {number} i */
  const pick = (i) => {
    const line = mdBlockLine(blocks[i]);
    if (line === null) return false;
    saved.line = line;
    saved.offset = Math.round(blocks[i].getBoundingClientRect().top - viewRect.top);
    saved.block = blocks[i];
    return true;
  };
  let found = false;
  for (let i = first; i >= 0 && i < blocks.length && !found; i++) {
    const top = blocks[i].getBoundingClientRect().top;
    if (top >= viewRect.bottom) break;
    if (top >= viewRect.top) found = pick(i);
  }
  for (let i = first; i >= 0 && !found; i--) found = pick(i);
  return saved;
}

/** @returns {MdSavedScroll | null} the position persisted by a previous view of this webview, if any */
function mdReadSavedScroll() {
  try {
    const value = /** @type {unknown} */ (getStateKey(MD_STATE_SCROLL_KEY));
    if (!value || typeof value !== 'object') return null;
    const { line, offset, top } = /** @type {Record<string, unknown>} */ (value);
    return {
      line: typeof line === 'number' && Number.isInteger(line) && line >= 0 ? line : null,
      offset: typeof offset === 'number' && Number.isFinite(offset) ? offset : 0,
      top: typeof top === 'number' && Number.isFinite(top) && top >= 0 ? top : 0,
    };
  } catch {
    return null;
  }
}

/**
 * Init: scroll to the persisted position and hold it while images and diagrams settle.
 * @param {HTMLElement} view
 * @param {HTMLElement} article
 * @param {MdSavedScroll | null} saved
 */
function mdRestoreScroll(view, article, saved) {
  if (!saved || (saved.line === null && saved.top <= 0)) return;
  /** @type {Element | null} */
  let anchor = null;
  if (saved.line !== null) {
    for (const block of Array.from(article.children)) {
      const line = mdBlockLine(block);
      if (line === null) continue;
      if (line > saved.line) break;
      anchor = block;
    }
  }
  // Even a block taller than the view, which starts above it, lands where it was (an estimated one could stay out of view
  // and never get its real height).
  mdLayOutBlock(article, anchor);
  // A line inside a long table, list or code block (a mode switch, Text edit): the view starts at that line, not at the block.
  const inner = anchor && saved.offset === 0 && saved.line !== null ? mdPosAt(saved.line) : null;
  if (inner && anchor !== inner.el && anchor?.contains(inner.el) && saved.line !== null) {
    const code = mdCodeLines(inner.el, mdFirstCodeLine(inner));
    const down = code && saved.line >= code.first ? code.top(saved.line) - inner.el.getBoundingClientRect().top : 0;
    mdKeepScroll(view, mdState.scroll, inner.el, -down, null);
    return;
  }
  mdKeepScroll(view, mdState.scroll, anchor, saved.offset, saved.top);
}

// ----- MARKDOWN: TABLE HEADERS -----
// (0.2.2) The header row of a table stays at the top of the view while the reader scrolls through that table. CSS moves the real
// <thead> with a scroll-driven animation (viewer.css, TABLE HEADERS): `position: sticky` cannot do it, a table scrolls sideways
// on its own. This code only tells the CSS which tables are at the top of the view and how far their header can
// go, and keeps what the reader is taken to out from under it.

/** A header higher than this part of the view stays in its place: it would leave too little room for the rows. */
const MD_HEAD_MAX_SHARE = 0.4;

/** Room (px) above what a link or a page jumps to (.md-view scroll-padding-top). */
const MD_JUMP_ROOM = 16;

/** The tables in the view (see mdWatchHeads), each with the height (px) of its header when that moves, else 0. @type {Map<Element, number>} */
const mdHeads = new Map();

/**
 * Marks the tables whose header stays in view (.md-long-table): plain rows with the same number of cells, as every Markdown
 * table. HTML tables with a caption or joined cells stay as they are.
 * @param {HTMLElement} holder
 */
function mdMarkHeads(holder) {
  for (const table of holder.querySelectorAll('table')) {
    table.classList.remove('md-long-table'); // a class of the file's own HTML
    const head = table.tHead;
    if (!head?.rows.length || !table.tBodies.length || table.caption || table.querySelector('[rowspan], [colspan]')) continue;
    const cells = head.rows[0].cells.length;
    if (Array.from(table.rows).some((row) => row.cells.length !== cells)) continue;
    table.classList.add('md-long-table');
    mdState.tablesNear?.observe(table);
  }
}

/** @param {HTMLElement} view */
function mdWatchHeads(view) {
  // Away from the view nothing is measured or moved: a file with thousands of tables.
  const sizes = new ResizeObserver((entries) =>
    mdPlaceHeads(view, entries.some((e) => e.target === view) ? mdHeads.keys() : new Set(entries.map((e) => e.target.closest('table')))),
  );
  sizes.observe(view);
  const observer = new IntersectionObserver(
    (entries) => {
      for (const { target: table, isIntersecting } of entries) {
        if (!(table instanceof HTMLTableElement) || !table.tHead) continue;
        if (isIntersecting) {
          if (!mdHeads.has(table)) mdHeads.set(table, 0);
          sizes.observe(table);
          sizes.observe(table.tHead);
        } else if (mdHeads.delete(table)) {
          sizes.unobserve(table);
          sizes.unobserve(table.tHead);
          table.classList.remove('md-head-moves');
        }
      }
      mdHeadRoom(view);
    },
    { root: view, rootMargin: '0px 0px -12% 0px' }, // what one Page Down (87.5 % of the view) can bring to the top
  );
  mdState.tablesNear = observer;
  onDispose(() => {
    sizes.disconnect();
    observer.disconnect();
    mdHeads.clear();
  });
  // A selection dragged up over the header goes on in the row under it: the header is before all rows, they would all be selected.
  view.addEventListener('pointerdown', ({ target }) => view.classList.toggle('md-selecting', target instanceof Element && !!target.closest('tbody')));
  for (const type of ['pointerup', 'pointercancel']) listen(window, type, () => view.classList.remove('md-selecting'));
}

/**
 * Measures these tables and lets their headers move (or not).
 * @param {HTMLElement} view
 * @param {Iterable<Element | null>} tables
 */
function mdPlaceHeads(view, tables) {
  /** @type {{ table: Element, head: HTMLElement, way: number, scale: number, height: number }[]} */
  const found = [];
  for (const table of tables) {
    const head = table instanceof HTMLTableElement ? table.tHead : null;
    // Not drawn yet (large document): its header is reported again when it is.
    if (!table || !head?.checkVisibility(/** @type {any} */ ({ contentVisibilityAuto: true }))) continue;
    const way = table.clientHeight - head.offsetHeight - 1;
    found.push({ table, head, way, scale: devicePixelRatio * mdCssZoom(head), height: way > 0 && mdHeadFits(head, view) ? head.getBoundingClientRect().height : 0 });
  }
  for (const { table, head, way, scale, height } of found) {
    mdHeads.set(table, height);
    table.classList.toggle('md-head-moves', height > 0);
    if (!height) continue;
    // In steps of one pixel of the screen: between two pixels its text and lines are not sharp. The start is a part of a
    // pixel that no layout position has, so that rounding never moves it up and down by one.
    const steps = Math.floor(way * scale);
    const start = -0.3 / scale;
    head.style.setProperty('--md-head-way', `${steps / scale}px`);
    head.style.setProperty('animation-timing-function', `steps(${steps})`);
    head.style.setProperty('animation-range', `exit-crossing ${start}px exit-crossing ${start + steps / scale}px`);
  }
  mdHeadRoom(view);
}

/**
 * Tells the browser how much of the view the header covers: a page (Page Down, Space) is shorter by that, and what the browser
 * brings into view (the focus, the end of a selection) stops below it. 4 px more for a focus ring.
 * @param {HTMLElement} view
 */
function mdHeadRoom(view) {
  let height = 0;
  for (const [table, high] of mdHeads) if (high > height && table.isConnected) height = high;
  const room = height + 4 > MD_JUMP_ROOM ? `${height + 4}px` : '';
  if (view.style.scrollPaddingTop === room) return;
  view.style.scrollPaddingTop = room;
  for (const tools of view.querySelectorAll('.md-code-tools')) mdSetToolsRoom(tools);
}

/**
 * The buttons of a code block take the room off again (viewer.css). The variable is on them only: on the view, every element of
 * the article got its style again (a stop of 20-90 ms while scrolling). @param {Element} tools
 */
function mdSetToolsRoom(tools) {
  if (tools instanceof HTMLElement) tools.style.setProperty('--md-room', mdState.view?.style.scrollPaddingTop ?? '');
}

/**
 * An update replaced a table the reader is in: its header is at the top in the same picture, not one or more later.
 * @param {HTMLElement} view
 * @param {Set<MdBlock>} blocks
 */
function mdPlaceNewHeads(view, blocks) {
  const box = view.getBoundingClientRect();
  const tables = Array.from(blocks, (block) => block.nodes)
    .flat()
    .flatMap((node) => (node instanceof Element ? [...(node.matches('.md-long-table') ? [node] : []), ...node.querySelectorAll('.md-long-table')] : []));
  mdPlaceHeads(view, tables.filter((table) => table.getBoundingClientRect().top < box.top && table.getBoundingClientRect().bottom > box.top));
}

/** @param {HTMLElement} head @param {Element} view */
function mdHeadFits(head, view) {
  return head.getBoundingClientRect().height <= view.clientHeight * MD_HEAD_MAX_SHARE;
}

/** Height (px) of the header that covers the top of the view while the row of `el` is there; 0 = none. @param {Element} el */
function mdHeadOver(el) {
  let height = 0;
  for (let table = el.closest('table'); table; table = table.parentElement?.closest('table') ?? null) {
    const { view } = mdState;
    const head = table.classList.contains('md-long-table') && !table.tHead?.contains(el) ? table.tHead : null;
    if (head && view && mdHeadFits(head, view)) height = Math.max(height, head.getBoundingClientRect().height);
  }
  return height;
}

/** How far (px) the table header around `el` is from its own place now; 0 when `el` is in none. @param {Element} el */
function mdHeadMoved(el) {
  const head = el.closest('.md-head-moves > thead');
  return head?.parentElement ? head.getBoundingClientRect().top - head.parentElement.getBoundingClientRect().top : 0;
}

// ----- MARKDOWN: MERMAID -----

const mdMermaid = {
  /** @type {Promise<typeof import('mermaid').default> | null} */
  loading: null,
  /** Theme the library is currently initialized with (initialized on first use, again only on theme change). */
  initialized: /** @type {MdMermaidTheme | null} */ (null),
  /** Theme derived from the current VS Code theme; null when the theme changed since (recomputed on demand). */
  current: /** @type {MdMermaidTheme | null} */ (null),
  /** source -> last rendered height in px, LRU: placeholder height of the next render. @type {Map<string, number>} */
  heights: new Map(),
  /** Serializes initialize+render so every SVG really has the theme it is cached under. */
  queue: /** @type {Promise<unknown>} */ (Promise.resolve()),
  /** theme + source -> result, LRU (Map keeps insertion order). @type {Map<string, MdDiagramResult>} */
  cache: new Map(),
  /** Diagram element -> cache key it should show (latest request wins). @type {WeakMap<Element, string>} */
  wanted: new WeakMap(),
  /** Diagram element -> cache key it currently shows. @type {WeakMap<Element, string>} */
  shown: new WeakMap(),
  nextId: 0,
  /** Number of real mermaid.render() calls (diagnostics). */
  renderCount: 0,
  loadErrorLogged: false,
};

/**
 * Mermaid theme for the current VS Code theme (cached until the theme changes, see mdObserveTheme).
 * @returns {MdMermaidTheme}
 */
function mdMermaidTheme() {
  if (!mdMermaid.current) mdMermaid.current = mdComputeMermaidTheme();
  return mdMermaid.current;
}

/**
 * Mermaid's 'base' theme with themeVariables taken from the VS Code theme: editor background / foreground, the focus
 * colour as accent (contrast border in high contrast), the chart colours for multi-colour diagrams (pie, mindmap,
 * timeline), the UI font. So a diagram matches any theme, not only a generic light or dark look. Colours are resolved
 * to opaque #rrggbb (mermaid derives further shades from them with its own colour library).
 * @returns {MdMermaidTheme}
 */
function mdComputeMermaidTheme() {
  const classes = document.body.classList;
  const hc = classes.contains('vscode-high-contrast') || classes.contains('vscode-high-contrast-light');
  const darkClass = !classes.contains('vscode-high-contrast-light') && (classes.contains('vscode-dark') || classes.contains('vscode-high-contrast'));
  const probe = document.createElement('span');
  probe.style.display = 'none';
  document.body.append(probe);
  /** @param {string} value CSS colour (var(--vscode-…, fallback)) @param {number[]} under */
  const color = (value, under) => {
    probe.style.color = '';
    probe.style.color = value;
    return mdOpaqueRgb(getComputedStyle(probe).color, under);
  };
  const bg = color(`var(--vscode-editor-background, ${darkClass ? '#1e1e1e' : '#ffffff'})`, darkClass ? [30, 30, 30] : [255, 255, 255]);
  const fg = color(`var(--vscode-editor-foreground, ${darkClass ? '#cccccc' : '#333333'})`, bg);
  const accent = color(hc ? 'var(--vscode-contrastBorder, var(--vscode-focusBorder, #0078d4))' : 'var(--vscode-focusBorder, #0078d4)', bg);
  const chart = (/** @type {string} */ name, /** @type {string} */ fallback) => color(`var(--vscode-charts-${name}, ${fallback})`, bg);
  const palette = [chart('blue', '#3794ff'), chart('orange', '#d18616'), chart('green', '#89d185'), chart('purple', '#b180d7'), chart('red', '#f14c4c'), chart('yellow', '#cca700')];
  probe.style.fontFamily = 'var(--vscode-font-family, system-ui, sans-serif)';
  const fontFamily = getComputedStyle(probe).fontFamily;
  probe.style.color = 'var(--vscode-widget-shadow, transparent)';
  const shadow = getComputedStyle(probe).color; // rgba() kept as it is: a translucent shadow
  probe.remove();

  const hex = (/** @type {number[]} */ c) => '#' + c.map((v) => Math.round(clamp(v, 0, 255)).toString(16).padStart(2, '0')).join('');
  /** `a` over `b` with weight t */
  const mix = (/** @type {number[]} */ a, /** @type {number[]} */ b, /** @type {number} */ t) => a.map((v, i) => v * t + b[i] * (1 - t));
  const [, orange, , , red, yellow] = palette;
  const dark = mdRelativeLuminance(bg) < 0.4;
  /** @type {Record<string, string | boolean>} */
  const variables = {
    darkMode: dark,
    background: hex(bg),
    fontFamily,
    // flat borders in the node colour (not mermaid's blue-to-orange gradient), the theme's widget shadow (none in HC)
    useGradient: false,
    dropShadow: /^rgba\(.*,\s*0\)$|^transparent$/.test(shadow) ? 'none' : `drop-shadow(1px 2px 2px ${shadow})`,
    primaryColor: hex(mix(accent, bg, 0.16)),
    primaryTextColor: hex(fg),
    primaryBorderColor: hex(hc ? accent : mix(accent, bg, 0.75)), // high contrast: the theme's border colour as is
    secondaryColor: hex(mix(orange, bg, 0.16)),
    secondaryTextColor: hex(fg),
    secondaryBorderColor: hex(mix(orange, bg, 0.7)),
    tertiaryColor: hex(mix(fg, bg, 0.06)),
    tertiaryTextColor: hex(fg),
    tertiaryBorderColor: hex(mix(fg, bg, 0.35)),
    lineColor: hex(hc ? fg : mix(fg, bg, 0.75)),
    textColor: hex(fg),
    nodeTextColor: hex(fg),
    titleColor: hex(fg),
    edgeLabelBackground: hex(bg),
    noteBkgColor: hex(mix(yellow, bg, 0.18)),
    noteTextColor: hex(fg),
    noteBorderColor: hex(mix(yellow, bg, 0.65)),
    errorBkgColor: hex(mix(red, bg, 0.2)),
    errorTextColor: hex(fg),
    pieStrokeColor: hex(bg),
    pieOuterStrokeColor: hex(mix(fg, bg, 0.4)),
    pieTitleTextColor: hex(fg),
    pieSectionTextColor: hex(dark ? bg : fg), // dark text reads best on the saturated chart colours
    pieLegendTextColor: hex(fg),
  };
  for (let i = 0; i < 12; i++) {
    const c = i < palette.length ? palette[i] : mix(palette[i - palette.length], bg, 0.55);
    variables[`pie${i + 1}`] = hex(c);
    variables[`cScale${i}`] = hex(mix(c, bg, 0.35));
    variables[`cScaleLabel${i}`] = hex(fg);
  }
  return { key: JSON.stringify(variables), dark, variables };
}

/**
 * Parses a computed colour (rgb() / rgba() / color(srgb …)) and composites it over `under`.
 * @param {string} css
 * @param {number[]} under opaque [r, g, b]
 * @returns {number[]} opaque [r, g, b]
 */
function mdOpaqueRgb(css, under) {
  let rgba = null;
  const rgb = /rgba?\(([^)]+)\)/.exec(css);
  if (rgb) {
    const p = rgb[1].split(/[\s,/]+/).filter(Boolean).map(Number);
    rgba = [p[0], p[1], p[2], p[3] === undefined ? 1 : p[3]];
  } else {
    const srgb = /color\(srgb ([\d.e-]+) ([\d.e-]+) ([\d.e-]+)(?: \/ ([\d.e-]+))?\)/.exec(css);
    if (srgb) rgba = [Number(srgb[1]) * 255, Number(srgb[2]) * 255, Number(srgb[3]) * 255, srgb[4] === undefined ? 1 : Number(srgb[4])];
  }
  if (!rgba || rgba.some((v) => !Number.isFinite(v))) return under.slice();
  const a = clamp(rgba[3], 0, 1);
  return [0, 1, 2].map((i) => rgba[i] * a + under[i] * (1 - a));
}

/**
 * WCAG relative luminance of an sRGB colour.
 * @param {number[]} rgb
 */
function mdRelativeLuminance(rgb) {
  const [r, g, b] = rgb.map((v) => {
    const c = v / 255;
    return c <= 0.03928 ? c / 12.92 : ((c + 0.055) / 1.055) ** 2.4;
  });
  return 0.2126 * r + 0.7152 * g + 0.0722 * b;
}

/**
 * Watches the theme: VS Code swaps the body class (vscode-light / vscode-dark / vscode-high-contrast) and rewrites the
 * --vscode-* variables on <html> (only the latter when switching between two themes of the same kind). When the
 * derived mermaid theme changes, the diagrams are re-rendered. Lives as long as the current view.
 * @param {() => void} [redraw]  (0.2.2) the diagram tab draws its one diagram itself
 */
function mdObserveTheme(redraw) {
  const observer = new MutationObserver(() => {
    mdMermaid.current = null;
    if (redraw) redraw();
    else if (mdState.view && mdMermaidTheme().key !== mdState.theme.key) mdRethemeDiagrams();
  });
  observer.observe(document.body, { attributes: true, attributeFilter: ['class', 'style'] });
  observer.observe(document.documentElement, { attributes: true, attributeFilter: ['class', 'style'] });
  onDispose(() => observer.disconnect());
}

/**
 * Theme changed: diagrams near the viewport are re-rendered now (or taken from the cache), the others keep their
 * old SVG until they come near the viewport (no layout jumps far away from what the user is reading).
 */
function mdRethemeDiagrams() {
  const theme = mdMermaidTheme();
  mdState.theme = theme;
  const article = mdState.article;
  if (!article) return;
  article.querySelectorAll('.mermaid').forEach((el) => {
    const div = /** @type {HTMLElement} */ (el);
    if (div.dataset.mermaidSource === undefined) return;
    if (!mdShowCachedDiagram(div, theme) && mdState.nearby.has(div)) void mdRenderDiagram(div, theme);
  });
}

/**
 * Creates the per-view IntersectionObserver that renders diagrams lazily as they approach the viewport.
 * @param {HTMLElement} view scroll container
 */
function mdObserveDiagrams(view) {
  mdState.nearby.clear();
  const observer = new IntersectionObserver(
    (entries) => {
      for (const entry of entries) {
        const div = /** @type {HTMLElement} */ (entry.target);
        if (!entry.isIntersecting) {
          mdState.nearby.delete(div);
          continue;
        }
        mdState.nearby.add(div);
        if (mdState.article && mdState.article.contains(div)) void mdRenderDiagram(div, mdMermaidTheme());
      }
    },
    { root: view, rootMargin: MD_DIAGRAM_ROOT_MARGIN },
  );
  const sizes = new ResizeObserver(mdOnDiagramResize);
  mdState.diagramObserver = observer;
  mdState.diagramSizes = sizes;
  onDispose(() => {
    observer.disconnect();
    sizes.disconnect();
    if (mdState.diagramObserver === observer) mdState.diagramObserver = null;
    if (mdState.diagramSizes === sizes) mdState.diagramSizes = null;
  });
}

/**
 * Keeps the lazy-render observer in sync with the article: watches the diagrams of inserted blocks (it reports
 * each one once right away) and forgets those of removed blocks.
 * @param {Node[]} added
 * @param {Node[]} removed
 */
function mdWatchDiagrams(added, removed) {
  const observer = mdState.diagramObserver;
  if (!observer) return;
  for (const node of removed) {
    for (const div of mdDiagramsIn(node)) {
      observer.unobserve(div);
      if (mdState.diagramSizes) mdState.diagramSizes.unobserve(div);
      mdState.nearby.delete(div);
    }
  }
  for (const node of added) for (const div of mdDiagramsIn(node)) observer.observe(div);
}

/**
 * @param {Node} node
 * @returns {Element[]} `.mermaid` elements in `node`, including `node` itself
 */
function mdDiagramsIn(node) {
  if (!(node instanceof Element)) return [];
  const list = Array.from(node.querySelectorAll('.mermaid'));
  if (node.classList.contains('mermaid')) list.unshift(node);
  return list;
}

/**
 * True while `div` belongs to the article on screen or to the update being prepared.
 * @param {Element} div
 */
function mdIsLiveDiagram(div) {
  return !!((mdState.article && mdState.article.contains(div)) || (mdState.pending && mdState.pending.contains(div)));
}

/**
 * Records the source of every diagram of a freshly sanitized container (`data-mermaid-source`), so later updates
 * and theme changes can re-render after the content was replaced by the SVG. Until its SVG is ready a diagram is an
 * empty placeholder ("Rendering diagram…" is CSS generated content): its source is neither shown nor matched by
 * find-in-page, and the placeholder is as tall as the diagram was last time (else an estimate from its number of
 * lines), so the page moves as little as possible when it renders.
 * @param {ParentNode} container
 * @returns {HTMLElement[]}
 */
function mdCollectDiagrams(container) {
  /** @type {HTMLElement[]} */
  const diagrams = [];
  container.querySelectorAll('.mermaid').forEach((el) => {
    const div = /** @type {HTMLElement} */ (el);
    const source = div.textContent || '';
    div.dataset.mermaidSource = source;
    div.textContent = '';
    div.classList.add('md-mermaid-pending');
    div.style.height = `${mdMermaid.heights.get(source) ?? mdEstimateDiagramHeight(source)}px`;
    div.setAttribute('aria-busy', 'true');
    diagrams.push(div);
  });
  return diagrams;
}

/**
 * Placeholder height of a diagram never rendered so far: grows with its number of lines (nodes, messages).
 * @param {string} source
 */
function mdEstimateDiagramHeight(source) {
  const lines = source.split('\n').filter((line) => line.trim() !== '').length;
  return clamp(40 + lines * 36, MD_DIAGRAM_MIN_HEIGHT, MD_DIAGRAM_MAX_ESTIMATE);
}

/**
 * Shows the diagram from the cache if possible.
 * @param {HTMLElement} div
 * @param {MdMermaidTheme} theme
 * @returns {boolean} false when it still has to be rendered
 */
function mdShowCachedDiagram(div, theme) {
  const source = div.dataset.mermaidSource || '';
  const key = mdMermaidKey(source, theme);
  mdMermaid.wanted.set(div, key);
  if (mdMermaid.shown.get(div) === key) return true;
  const hit = mdCacheGet(key);
  if (!hit) return false;
  mdShowDiagramResult(div, key, source, hit);
  return true;
}

/**
 * Renders one diagram for `theme` (cache first). Never throws: failures become an error box in the diagram.
 * @param {HTMLElement} div
 * @param {MdMermaidTheme} theme
 * @returns {Promise<void>}
 */
async function mdRenderDiagram(div, theme) {
  if (mdShowCachedDiagram(div, theme)) return;
  const source = div.dataset.mermaidSource || '';
  const key = mdMermaidKey(source, theme);
  // Superseded (theme switched again, newer request) or thrown away (newer update, view disposed): skip the work.
  const stillWanted = () => mdMermaid.wanted.get(div) === key && mdIsLiveDiagram(div);
  const result = await mdRenderMermaidSource(source, theme, stillWanted);
  if (!result || !stillWanted()) return;
  mdShowDiagramResult(div, key, source, result);
}

/**
 * @param {string} source
 * @param {MdMermaidTheme} theme
 */
function mdMermaidKey(source, theme) {
  return theme.key + '\n' + source;
}

/** @returns {Promise<typeof import('mermaid').default>} */
function mdLoadMermaid() {
  if (!mdMermaid.loading) {
    mdMermaid.loading = import('mermaid').then(
      (mod) => mod.default,
      (err) => {
        mdMermaid.loading = null; // allow a retry on the next render
        throw err;
      },
    );
  }
  return mdMermaid.loading;
}

/**
 * Renders a mermaid source to SVG through the serialized queue; results (including syntax errors) are cached.
 * Yields to the event loop before each render so input and painting are never blocked for long.
 * @param {string} source
 * @param {MdMermaidTheme} theme
 * @param {() => boolean} stillWanted checked when the job's turn comes; false skips it (resolves null)
 * @returns {Promise<MdDiagramResult | null>}
 */
function mdRenderMermaidSource(source, theme, stillWanted) {
  const key = mdMermaidKey(source, theme);
  const hit = mdCacheGet(key);
  if (hit) return Promise.resolve(hit);
  const task = mdMermaid.queue.then(async () => {
    const queuedHit = mdCacheGet(key); // an identical diagram may have been rendered while this one waited
    if (queuedHit) return queuedHit;
    if (!stillWanted()) return null;
    await mdDelay(0); // macrotask boundary between diagrams (mermaid's own awaits are microtasks)
    if (!stillWanted()) return null;
    let mermaid;
    try {
      mermaid = await mdLoadMermaid();
    } catch (err) {
      const message = 'Mermaid could not be loaded: ' + mdErrorMessage(err);
      if (!mdMermaid.loadErrorLogged) {
        mdMermaid.loadErrorLogged = true;
        log('error', message);
      }
      return /** @type {MdDiagramResult} */ ({ error: message, transient: true }); // not cached: retried later
    }
    if (!mdMermaid.initialized || mdMermaid.initialized.key !== theme.key) {
      mermaid.initialize({ startOnLoad: false, securityLevel: 'strict', theme: 'base', themeVariables: theme.variables, suppressErrorRendering: true });
      mdMermaid.initialized = theme;
    }
    const id = 'md-mermaid-' + ++mdMermaid.nextId;
    mdMermaid.renderCount++;
    /** @type {MdDiagramResult} */
    let result;
    try {
      const { svg } = await mermaid.render(id, source);
      result = { svg, id };
    } catch (err) {
      mdRemoveMermaidLeftovers(id);
      result = { error: mdErrorMessage(err) };
    }
    mdCacheSet(key, result);
    return result;
  });
  mdMermaid.queue = task.catch(() => undefined);
  return task;
}

/**
 * Removes temporary nodes mermaid may leave in <body> when a render fails.
 * @param {string} id
 */
function mdRemoveMermaidLeftovers(id) {
  for (const leftover of ['d' + id, 'i' + id, id]) {
    const el = document.getElementById(leftover);
    if (el && !(mdState.view && mdState.view.contains(el))) el.remove();
  }
}

/**
 * @param {HTMLElement} div
 * @param {string} key
 * @param {string} source
 * @param {MdDiagramResult} result
 */
function mdShowDiagramResult(div, key, source, result) {
  div.classList.remove('md-mermaid-pending');
  div.style.removeProperty('height'); // the placeholder height (mdCollectDiagrams)
  div.classList.remove('md-diagram-sized');
  div.removeAttribute('aria-busy');
  const refocus = mdDiagramKeepFocus(div);
  if (typeof result.svg === 'string') {
    // Parse inertly, strip anything executable (defense in depth on top of securityLevel 'strict' + CSP), insert.
    const template = document.createElement('template');
    template.innerHTML = mdFreshSvgIds(result.svg, result.id);
    mdHardenSvg(template.content);
    div.classList.remove('md-mermaid-failed');
    div.replaceChildren(template.content);
    mdAttachDiagramTools(div);
    refocus();
  } else {
    div.classList.add('md-mermaid-failed');
    div.replaceChildren(mdDiagramErrorBox(result.error || 'Unknown error.', source));
  }
  // A transient failure (library could not be loaded) is retried the next time the diagram comes into view.
  if (result.transient) mdMermaid.shown.delete(div);
  else mdMermaid.shown.set(div, key);
  // Its rendered height becomes the placeholder height of the next render of this source (measured after layout).
  if (!result.transient && mdState.diagramSizes) mdState.diagramSizes.observe(div);
  // The diagram changed height: keep a held scroll position where it was.
  if (mdState.view && mdState.article && mdState.article.contains(div)) mdHoldScroll(mdState.view, mdState.scroll);
}

/**
 * A cached SVG can be on screen several times (identical diagrams, a block rebuilt by an update), and mermaid prefixes
 * every id in it (markers, gradients, the svg's own id its <style> is scoped to) with the id it was rendered under.
 * Each copy gets a fresh prefix, so ids stay unique in the page and `url(#…)` references stay inside their diagram.
 * @param {string} svg
 * @param {string | undefined} id render id of `svg`
 * @returns {string}
 */
function mdFreshSvgIds(svg, id) {
  if (!id) return svg;
  const fresh = 'md-mermaid-' + ++mdMermaid.nextId;
  // The render id ends in digits: a following digit belongs to another id (md-mermaid-1 vs md-mermaid-12).
  return svg.replace(new RegExp(id.replace(/[.*+?^${}()|[\]\\]/g, '\\$&') + '(?![0-9])', 'g'), fresh);
}

/**
 * ResizeObserver callback: remembers the height of rendered diagrams (LRU by source), see mdCollectDiagrams.
 * @param {ResizeObserverEntry[]} entries
 */
function mdOnDiagramResize(entries) {
  const heights = mdMermaid.heights;
  for (const entry of entries) {
    const div = /** @type {HTMLElement} */ (entry.target);
    const source = div.dataset.mermaidSource;
    const box = entry.borderBoxSize && entry.borderBoxSize[0];
    const height = Math.round(box ? box.blockSize : entry.contentRect.height);
    if (source === undefined || height <= 0 || div.classList.contains('md-mermaid-pending')) continue;
    div.querySelector(':scope > .md-diagram-resize')?.setAttribute('aria-valuenow', String(height));
    if (div.classList.contains('md-diagram-sized')) continue; // the user's height, not the diagram's
    heights.delete(source); // refresh LRU position
    heights.set(source, height);
  }
  while (heights.size > MD_MERMAID_CACHE_MAX * 4) {
    const oldest = heights.keys().next();
    if (oldest.done) break;
    heights.delete(oldest.value);
  }
}

/**
 * @param {DocumentFragment} fragment
 */
function mdHardenSvg(fragment) {
  fragment.querySelectorAll('script').forEach((el) => el.remove());
  fragment.querySelectorAll('*').forEach((el) => {
    for (const attr of Array.from(el.attributes)) {
      const name = attr.name.toLowerCase();
      const isLink = name === 'href' || name === 'xlink:href' || name === 'src';
      if (name.startsWith('on') || (isLink && /^\s*(javascript|vbscript|data:text\/html)/i.test(attr.value))) {
        el.removeAttribute(attr.name);
      }
    }
  });
}

/**
 * Readable per-diagram error: what went wrong plus the diagram source. Never breaks the rest of the page.
 * @param {string} message
 * @param {string} source
 * @returns {HTMLElement}
 */
function mdDiagramErrorBox(message, source) {
  const box = h(
    'div',
    { class: 'md-mermaid-error', role: 'note', 'aria-label': 'Mermaid diagram error' },
    h('div', { class: 'md-mermaid-error-title' }, 'Mermaid diagram could not be rendered'),
    h('pre', { class: 'md-mermaid-error-message' }, message.trim()),
    h('div', { class: 'md-mermaid-error-label' }, 'Diagram source'),
    h('pre', { class: 'md-mermaid-error-source' }, h('code', null, source.replace(/\n$/, ''))),
  );
  mdAddCopyButtons(box); // the source block can be copied like any other code block
  return box;
}

/**
 * @param {string} key
 * @returns {MdDiagramResult | undefined}
 */
function mdCacheGet(key) {
  const value = mdMermaid.cache.get(key);
  if (value) {
    mdMermaid.cache.delete(key); // refresh LRU position
    mdMermaid.cache.set(key, value);
  }
  return value;
}

/**
 * @param {string} key
 * @param {MdDiagramResult} value
 */
function mdCacheSet(key, value) {
  mdMermaid.cache.set(key, value);
  while (mdMermaid.cache.size > MD_MERMAID_CACHE_MAX) {
    const oldest = mdMermaid.cache.keys().next();
    if (oldest.done) break;
    mdMermaid.cache.delete(oldest.value);
  }
}

// ----- MARKDOWN: DIAGRAM TOOLS -----
// (0.2.1, D5) A small toolbar over every drawn diagram: zoom in, zoom out, fit, copy, save as SVG or PNG, full screen.
// Dragging pans a zoomed diagram; Ctrl+wheel zooms at the pointer. The toolbar takes no room (absolutely placed, shown on hover
// or focus) and is added after the SVG (mdShowDiagramResult), so a diagram is drawn exactly as before. Nothing here writes
// the Markdown file: copy uses the clipboard, save asks the host for a new image file (`saveDiagram`).
// The view of each diagram is `translate(x, y) scale(s)` on its <svg> (transform-origin 0 0); the box of the diagram keeps its size.

const MD_DIAGRAM_ZOOM_MIN = 0.25;
const MD_DIAGRAM_ZOOM_MAX = 8;
const MD_DIAGRAM_ZOOM_STEP = 1.25;
const MD_DIAGRAM_PAN_STEP = 40;
/** A PNG is drawn at twice the size of the diagram, but no side gets longer than this many pixels... */
const MD_DIAGRAM_PNG_MAX_SIDE = 16384;
/** ...and it has no more pixels than this (memory, and the time the page is blocked while it is drawn). */
const MD_DIAGRAM_PNG_MAX_PIXELS = 24e6;
/** The PNG is drawn in bands of about this many pixels, one per task (see mdDiagramPng). */
const MD_DIAGRAM_PNG_BAND_PIXELS = 1e6;
/** The pointer must move this far (px) before a press on a zoomed diagram is a drag (and not a click on a link in it). */
const MD_DIAGRAM_DRAG_SLOP = 4;
const MD_DIAGRAM_DONE_MS = 1600;
/** The same limit as MAX_DIAGRAM_SOURCE_LENGTH in viewerProvider.ts: the host ignores a longer source. */
const MD_DIAGRAM_TAB_SOURCE_MAX = 200_000;

/**
 * @typedef {{ s: number, x: number, y: number }} MdDiagramView  zoom and offset (px) of the SVG inside its box
 * @typedef {{ act: string, label: string, keys?: string }} MdDiagramTool
 * @typedef {'full' | 'tab' | 'image'} MdDiagramPlace  what fills the panel: a diagram, the tab of a diagram, an image
 */

/** @type {MdDiagramTool[]} */
const MD_DIAGRAM_TOOLS = [
  { act: 'zoomIn', label: 'Zoom in', keys: '+' },
  { act: 'zoomOut', label: 'Zoom out', keys: '-' },
  { act: 'fit', label: 'Fit to screen', keys: '0' },
  { act: 'copy', label: 'Copy diagram' },
  { act: 'saveSvg', label: 'Save as SVG' },
  { act: 'savePng', label: 'Save as PNG' },
  { act: 'openTab', label: 'Open in a new tab' },
  { act: 'full', label: 'Open full screen' },
];
const MD_DIAGRAM_TOOLS_HINT =
  'Plus and minus zoom, 0 fits the diagram. Drag, or hold Shift and press an arrow key, to move a zoomed diagram. Left and right arrow keys move between the tools.';
/** The tools of an image in full screen (0.2.2); copy and open are in the image menu. */
const MD_IMAGE_TOOLS = ['zoomIn', 'zoomOut', 'fit', 'full'];

/** Zoom and offset of each diagram box (or full-screen stage); kept when the diagram is drawn again (theme change). @type {WeakMap<HTMLElement, MdDiagramView>} */
const mdDiagramViews = new WeakMap();
/**
 * The full-screen view that is open, if any; `status` is its own live region (the page behind it is inert). (0.2.2) `tab`: this
 * webview is the tab of one diagram, the view stays open.
 * @type {{ overlay: HTMLElement, opener: Element | null, status: HTMLElement, tab?: true } | null}
 */
let mdDiagramFull = null;
/** The tools that mdDiagramToolbar made: a button of the document with the same class does nothing (no pastejacking). @type {WeakSet<Element>} */
const mdDiagramButtons = new WeakSet();
/** A drag of a diagram in progress, and whether the click that ends it must be ignored. */
const mdDiagramDrag = { suppressClick: false };
/** @type {WeakMap<HTMLElement, number>} */
const mdDiagramDoneTimers = new WeakMap();

/**
 * Adds the toolbar to a diagram whose SVG was just drawn, and shows the zoom it had before (a redraw keeps the view).
 * @param {HTMLElement} div  the `.mermaid` box
 */
function mdAttachDiagramTools(div) {
  div.append(mdDiagramToolbar('box'), mdDiagramResizeHandle(div));
  // Not on the whole preview: a blocking wheel listener there would make every scroll wait for the page's main thread.
  div.addEventListener('wheel', mdDiagramOnWheel, { passive: false });
  mdDiagramApplyHeight(div);
  mdDiagramApply(div);
}

/**
 * (0.2.2) A redraw (theme change) replaces the links and the tools of a diagram: the control that had the focus gets it back.
 * @param {HTMLElement} host
 * @returns {() => void}  call it when the new picture and its tools are in place
 */
function mdDiagramKeepFocus(host) {
  const controls = () => Array.from(host.querySelectorAll('a, .md-diagram-btn, .md-diagram-resize'));
  const at = controls().findIndex((el) => el === document.activeElement);
  return () => {
    const el = controls()[at];
    if (el instanceof HTMLElement || el instanceof SVGElement) el.focus({ preventScroll: true });
  };
}

/**
 * @param {MdDiagramPlace | 'box'} place  over the diagram, in the full-screen view (its last tool closes the view instead of
 *   opening it), in the tab of the diagram, or in the full-screen view of an image
 * @returns {HTMLElement}
 */
function mdDiagramToolbar(place) {
  const image = place === 'image';
  const full = place === 'full' || image;
  const tools = MD_DIAGRAM_TOOLS.filter((tool) => (image ? MD_IMAGE_TOOLS.includes(tool.act) : place === 'box' || (tool.act !== 'openTab' && (full || tool.act !== 'full'))));
  const bar = h('div', {
    class: 'md-diagram-tools',
    role: 'toolbar',
    'aria-label': image ? 'Image tools' : 'Diagram tools',
    'aria-orientation': 'horizontal',
    'aria-description': mdDiagramHint(place),
  });
  tools.forEach((tool, index) => {
    const act = full && tool.act === 'full' ? 'closeFull' : tool.act;
    const label = full && tool.act === 'full' ? 'Close full screen' : tool.label;
    const keys = full && tool.act === 'full' ? 'Escape' : tool.keys;
    const button = h('button', {
      class: 'md-diagram-btn',
      type: 'button',
      tabindex: index === 0 ? '0' : '-1',
      title: keys ? `${label} (${keys})` : label,
      'aria-label': label,
      'aria-keyshortcuts': keys && keys !== 'Escape' ? keys : null,
      dataset: { act },
    });
    mdDiagramButtons.add(button);
    bar.append(button);
  });
  return bar;
}

/** @param {MdDiagramPlace | 'box'} place */
function mdDiagramHint(place) {
  return place === 'image' ? MD_DIAGRAM_TOOLS_HINT.replaceAll('diagram', 'image') : MD_DIAGRAM_TOOLS_HINT;
}

/**
 * The box a tool acts on: the `.mermaid` div, or the stage of the full-screen view.
 * @param {Element} el  the toolbar, a button of it, or the box itself
 * @returns {HTMLElement | null}
 */
function mdDiagramHostOf(el) {
  // Only the stage this code made counts (the document can have an element with the same class).
  if (mdDiagramFull && mdDiagramFull.overlay.contains(el)) {
    const stage = mdDiagramFull.overlay.querySelector(':scope > .md-diagram-stage');
    return stage instanceof HTMLElement ? stage : null;
  }
  const box = el.closest('.mermaid');
  return box instanceof HTMLElement ? box : null;
}

/** The number of a diagram in the document (1 = the first). @param {HTMLElement} host @returns {string} */
function mdDiagramIndex(host) {
  return host.dataset.diagramIndex || String(Array.from(mdState.article ? mdState.article.querySelectorAll('.mermaid') : []).indexOf(host) + 1);
}

/**
 * @param {HTMLElement} host
 * @returns {SVGSVGElement | null}
 */
function mdDiagramSvg(host) {
  const svg = host.querySelector(':scope > svg');
  return svg instanceof SVGSVGElement ? svg : null;
}

/** What the zoom and the drag act on: the SVG of a diagram, or the image in full screen. @param {HTMLElement} host */
function mdDiagramShown(host) {
  const img = host.classList.contains('md-diagram-stage') ? host.querySelector(':scope > img') : null;
  return img instanceof HTMLImageElement ? img : mdDiagramSvg(host);
}

/** The largest zoom. An image can always be seen at its own size, also a very tall one. @param {SVGSVGElement | HTMLImageElement} shown */
function mdDiagramZoomMax(shown) {
  return shown instanceof HTMLImageElement ? Math.max(MD_DIAGRAM_ZOOM_MAX, shown.naturalWidth / (shown.offsetWidth || 1)) : MD_DIAGRAM_ZOOM_MAX;
}

/**
 * @param {HTMLElement} host
 * @returns {MdDiagramView}
 */
function mdDiagramState(host) {
  let state = mdDiagramViews.get(host);
  if (!state) {
    state = { s: 1, x: 0, y: 0 };
    mdDiagramViews.set(host, state);
  }
  return state;
}

/**
 * Where the SVG sits in its box without the view (zoom and offset), measured in the padding box of the box.
 * @param {HTMLElement} host
 * @param {SVGSVGElement | HTMLImageElement} svg
 * @returns {{ left: number, top: number, width: number, height: number }}
 */
function mdDiagramBase(host, svg) {
  const kept = svg.style.transform;
  svg.style.transform = 'none';
  const at = svg.getBoundingClientRect();
  const box = host.getBoundingClientRect();
  svg.style.transform = kept;
  const zoom = mdCssZoom(host); // of the page (0.2.2)
  return { left: (at.left - box.left) / zoom - host.clientLeft, top: (at.top - box.top) / zoom - host.clientTop, width: at.width / zoom, height: at.height / zoom };
}

/**
 * Keeps the zoomed SVG over its box: larger than the box it covers it, smaller it stays inside.
 * @param {HTMLElement} host
 * @param {SVGSVGElement | HTMLImageElement} svg
 * @param {MdDiagramView} state
 */
function mdDiagramClamp(host, svg, state) {
  const base = mdDiagramBase(host, svg);
  const axis = (/** @type {number} */ offset, /** @type {number} */ size, /** @type {number} */ box, /** @type {number} */ pos) => {
    const scaled = size * state.s;
    const lo = scaled >= box ? box - scaled : 0;
    const hi = scaled >= box ? 0 : box - scaled;
    return clamp(offset + pos, lo, hi) - offset;
  };
  state.x = axis(base.left, base.width, host.clientWidth, state.x);
  state.y = axis(base.top, base.height, host.clientHeight, state.y);
}

/**
 * Puts the view of `host` on its SVG and updates the tools that depend on it.
 * @param {HTMLElement} host
 */
function mdDiagramApply(host) {
  const svg = mdDiagramShown(host);
  const state = mdDiagramViews.get(host);
  if (!svg) return;
  const moved = !!state && (state.s !== 1 || state.x !== 0 || state.y !== 0);
  if (state && moved) {
    if (host.clientWidth > 0) mdDiagramClamp(host, svg, state); // not laid out yet (off-DOM): nothing to clamp to
    svg.style.transformOrigin = '0 0';
    svg.style.transform = `translate(${state.x}px, ${state.y}px) scale(${state.s})`;
  } else {
    svg.style.removeProperty('transform');
    svg.style.removeProperty('transform-origin');
  }
  host.classList.toggle('md-diagram-moved', moved);
  const bar = host.classList.contains('md-diagram-stage') ? host.parentElement && host.parentElement.querySelector('.md-diagram-tools') : host.querySelector(':scope > .md-diagram-tools');
  if (!bar) return;
  const zoom = state ? state.s : 1;
  const limit = { zoomIn: zoom >= mdDiagramZoomMax(svg), zoomOut: zoom <= MD_DIAGRAM_ZOOM_MIN };
  for (const [act, off] of Object.entries(limit)) {
    const button = bar.querySelector(`[data-act="${act}"]`);
    if (button) button.setAttribute('aria-disabled', off ? 'true' : 'false');
  }
}

/**
 * Zooms by `factor` around a point (client coordinates; the middle of the box when absent).
 * @param {HTMLElement} host
 * @param {number} factor
 * @param {{ x: number, y: number }} [at]
 */
function mdDiagramZoom(host, factor, at) {
  const svg = mdDiagramShown(host);
  if (!svg) return;
  const state = mdDiagramState(host);
  let next = clamp(state.s * factor, MD_DIAGRAM_ZOOM_MIN, mdDiagramZoomMax(svg));
  if (Math.abs(next - 1) < 1e-6) next = 1; // 1.25 up and 1.25 down meet again at exactly 1
  if (next === state.s) return;
  const box = host.getBoundingClientRect();
  const base = mdDiagramBase(host, svg);
  const zoom = mdCssZoom(host);
  // The point in the box, measured from where the SVG starts without the view.
  const qx = (at ? (at.x - box.left) / zoom - host.clientLeft : host.clientWidth / 2) - base.left;
  const qy = (at ? (at.y - box.top) / zoom - host.clientTop : host.clientHeight / 2) - base.top;
  const ratio = next / state.s;
  state.x = qx - ratio * (qx - state.x);
  state.y = qy - ratio * (qy - state.y);
  state.s = next;
  if (next === 1) {
    state.x = 0;
    state.y = 0;
  }
  mdDiagramApply(host);
}

/** @param {HTMLElement} host */
function mdDiagramFit(host) {
  mdDiagramViews.set(host, { s: 1, x: 0, y: 0 });
  mdDiagramApply(host);
}

/**
 * @param {HTMLElement} host
 * @param {number} dx
 * @param {number} dy
 */
function mdDiagramPan(host, dx, dy) {
  const state = mdDiagramViews.get(host);
  if (!state || !host.classList.contains('md-diagram-moved')) return; // a diagram at its normal size does not move
  state.x += dx;
  state.y += dy;
  mdDiagramApply(host);
}

/**
 * A click on a tool (the view's delegated click handler and the full-screen view call this).
 * @param {HTMLElement} button
 */
function mdDiagramToolClick(button) {
  const host = mdDiagramButtons.has(button) ? mdDiagramHostOf(button) : null;
  if (!host || button.getAttribute('aria-disabled') === 'true') return;
  switch (button.dataset.act) {
    case 'zoomIn':
      mdDiagramZoom(host, MD_DIAGRAM_ZOOM_STEP);
      break;
    case 'zoomOut':
      mdDiagramZoom(host, 1 / MD_DIAGRAM_ZOOM_STEP);
      break;
    case 'fit':
      mdDiagramFit(host);
      break;
    case 'copy':
      mdDiagramBusy(button, () => mdDiagramCopy(host, button));
      break;
    case 'saveSvg':
      mdDiagramBusy(button, () => mdDiagramSave(host, 'svg', button));
      break;
    case 'savePng':
      mdDiagramBusy(button, () => mdDiagramSave(host, 'png', button));
      break;
    case 'openTab':
      if ((host.dataset.mermaidSource || '').length > MD_DIAGRAM_TAB_SOURCE_MAX) {
        mdFlash('This diagram is too long to open in a new tab.');
        break;
      }
      post({ type: 'openDiagram', index: Number(mdDiagramIndex(host)), source: host.dataset.mermaidSource || '' });
      break;
    case 'full':
      mdDiagramOpenFull(host, button);
      break;
    case 'closeFull':
      mdDiagramCloseFull();
      break;
  }
}

/**
 * A copy or save can block the page for a moment (a large PNG): the tool shows it is busy and ignores clicks until the job ends.
 * @param {HTMLElement} button
 * @param {() => Promise<void>} job
 */
function mdDiagramBusy(button, job) {
  button.setAttribute('aria-disabled', 'true');
  button.dataset.state = 'busy';
  void job().finally(() => {
    button.setAttribute('aria-disabled', 'false');
    if (button.dataset.state === 'busy') button.removeAttribute('data-state');
  });
}

/**
 * Keys in a toolbar or in the full-screen stage: arrows move along the tools, +, - and 0 zoom, Shift+arrows (and plain arrows
 * in the full-screen stage) move the diagram, Escape closes the full-screen view.
 * @param {KeyboardEvent} event
 */
function mdDiagramOnKeyDown(event) {
  const target = event.target instanceof Element ? event.target : null;
  if (!target || event.ctrlKey || event.metaKey || event.altKey || event.isComposing) return;
  const bar = target.closest('.md-diagram-tools');
  const stage = target.closest('.md-diagram-stage');
  if (!bar && !stage) return;
  if (event.key === 'Escape' && mdDiagramFull && !mdDiagramFull.tab) {
    event.preventDefault();
    event.stopPropagation();
    mdDiagramCloseFull();
    return;
  }
  const host = mdDiagramHostOf(target);
  if (!host) return;
  const key = event.key;
  if (bar && !event.shiftKey && ['ArrowLeft', 'ArrowRight', 'Home', 'End'].includes(key)) {
    const buttons = Array.from(bar.querySelectorAll('.md-diagram-btn'));
    const at = buttons.indexOf(/** @type {Element} */ (target.closest('.md-diagram-btn')));
    const step = key === 'ArrowLeft' ? -1 : key === 'ArrowRight' ? 1 : 0;
    const next = key === 'Home' ? 0 : key === 'End' ? buttons.length - 1 : clamp(at + step, 0, buttons.length - 1);
    buttons.forEach((b, i) => b.setAttribute('tabindex', i === next ? '0' : '-1'));
    if (buttons[next] instanceof HTMLElement) buttons[next].focus();
    event.preventDefault();
    return;
  }
  const pan = { ArrowLeft: [MD_DIAGRAM_PAN_STEP, 0], ArrowRight: [-MD_DIAGRAM_PAN_STEP, 0], ArrowUp: [0, MD_DIAGRAM_PAN_STEP], ArrowDown: [0, -MD_DIAGRAM_PAN_STEP] }[/** @type {'ArrowLeft'} */ (key)];
  if (pan && (event.shiftKey || (stage && !bar))) {
    mdDiagramPan(host, pan[0], pan[1]);
    event.preventDefault();
    return;
  }
  if (key === '+' || key === '=') mdDiagramZoom(host, MD_DIAGRAM_ZOOM_STEP);
  else if (key === '-' || key === '_') mdDiagramZoom(host, 1 / MD_DIAGRAM_ZOOM_STEP);
  else if (key === '0') mdDiagramFit(host);
  else return;
  event.preventDefault();
}

/**
 * Roving focus: the tool that has the focus is the one in the tab order.
 * @param {FocusEvent} event
 */
function mdDiagramOnFocusIn(event) {
  const button = event.target instanceof Element ? event.target.closest('.md-diagram-btn') : null;
  const bar = button && button.parentElement;
  if (!bar || !bar.classList.contains('md-diagram-tools')) return;
  bar.querySelectorAll('.md-diagram-btn').forEach((b) => b.setAttribute('tabindex', b === button ? '0' : '-1'));
}

/**
 * Ctrl+wheel (also a pinch on a trackpad) zooms at the pointer. A plain wheel scrolls the page as always.
 * @param {WheelEvent} event
 */
function mdDiagramOnWheel(event) {
  if (!event.ctrlKey || !(event.target instanceof Element)) return;
  const host = mdDiagramHostOf(event.target);
  if (!host || !mdDiagramShown(host)) return;
  event.preventDefault();
  mdDiagramZoom(host, Math.exp(-event.deltaY * 0.0025), { x: event.clientX, y: event.clientY });
}

/**
 * A press on a zoomed diagram starts a drag that moves it. The tools and a diagram that is not zoomed are left alone.
 * @param {PointerEvent} event
 */
function mdDiagramOnPointerDown(event) {
  mdDiagramDrag.suppressClick = false;
  if (event.button !== 0 || !(event.target instanceof Element) || event.target.closest('.md-diagram-tools')) return;
  const host = mdDiagramHostOf(event.target);
  if (!host || !host.classList.contains('md-diagram-moved')) return;
  event.preventDefault();
  let last = { x: event.clientX, y: event.clientY };
  let travelled = 0;
  host.classList.add('md-diagram-dragging');
  const move = (/** @type {PointerEvent} */ e) => {
    if (!e.buttons) return end(e); // released outside the window, before the capture
    travelled += Math.abs(e.clientX - last.x) + Math.abs(e.clientY - last.y);
    // Not at the press: the browser sends the click to the element with the capture, so a link would never open.
    if (travelled > MD_DIAGRAM_DRAG_SLOP && !host.hasPointerCapture(e.pointerId)) host.setPointerCapture(e.pointerId);
    const zoom = mdCssZoom(host);
    mdDiagramPan(host, (e.clientX - last.x) / zoom, (e.clientY - last.y) / zoom);
    last = { x: e.clientX, y: e.clientY };
  };
  const end = (/** @type {PointerEvent} */ e) => {
    document.removeEventListener('pointermove', move);
    document.removeEventListener('pointerup', end);
    document.removeEventListener('pointercancel', end);
    host.classList.remove('md-diagram-dragging');
    if (e.type !== 'pointerup' || travelled <= MD_DIAGRAM_DRAG_SLOP) return;
    mdDiagramDrag.suppressClick = true;
    window.setTimeout(() => (mdDiagramDrag.suppressClick = false)); // only the click of this release, not a later key press
  };
  // On the document: a short press can end outside the box, before the capture.
  document.addEventListener('pointermove', move);
  document.addEventListener('pointerup', end);
  document.addEventListener('pointercancel', end);
}

// ----- diagram image: SVG text, PNG, copy, save -----

/**
 * The diagram as a stand-alone SVG document: the view (zoom) removed, a size from the view box, the page's background colour
 * (the diagram colours come from the theme and need it), the XML namespaces.
 * @param {SVGSVGElement} svg
 * @returns {{ text: string, width: number, height: number, background: string }}
 */
function mdDiagramSvgText(svg) {
  const copy = /** @type {SVGSVGElement} */ (svg.cloneNode(true));
  copy.style.removeProperty('transform');
  copy.style.removeProperty('transform-origin');
  copy.style.removeProperty('max-width');
  const box = (copy.getAttribute('viewBox') || '').trim().split(/[\s,]+/).map(Number);
  const size = box.length === 4 && box.every(Number.isFinite) ? { w: box[2], h: box[3] } : { w: svg.getBoundingClientRect().width, h: svg.getBoundingClientRect().height };
  const width = Math.max(1, Math.ceil(size.w));
  const height = Math.max(1, Math.ceil(size.h));
  const back = getComputedStyle(document.body).backgroundColor;
  const background = back && back !== 'rgba(0, 0, 0, 0)' && back !== 'transparent' ? back : '#ffffff';
  copy.setAttribute('width', String(width));
  copy.setAttribute('height', String(height));
  copy.setAttribute('xmlns', 'http://www.w3.org/2000/svg');
  copy.setAttribute('xmlns:xlink', 'http://www.w3.org/1999/xlink');
  copy.style.backgroundColor = background;
  return { text: new XMLSerializer().serializeToString(copy), width, height, background };
}

/**
 * The diagram as a PNG, twice the size of the diagram where that fits (see MD_DIAGRAM_PNG_MAX_SIDE and _MAX_PIXELS).
 * @param {SVGSVGElement} svg
 * @returns {Promise<Blob>}
 */
async function mdDiagramPng(svg) {
  const image = mdDiagramSvgText(svg);
  const scale = Math.min(2, MD_DIAGRAM_PNG_MAX_SIDE / Math.max(image.width, image.height), Math.sqrt(MD_DIAGRAM_PNG_MAX_PIXELS / (image.width * image.height)));
  const picture = new Image();
  await new Promise((resolve, reject) => {
    picture.onload = resolve;
    picture.onerror = () => reject(new Error('The browser could not draw the diagram.'));
    picture.src = 'data:image/svg+xml;charset=utf-8,' + encodeURIComponent(image.text);
  });
  const canvas = new OffscreenCanvas(Math.max(1, Math.round(image.width * scale)), Math.max(1, Math.round(image.height * scale)));
  const context = canvas.getContext('2d', { willReadFrequently: true });
  if (!context) throw new Error('No canvas.');
  context.fillStyle = image.background;
  context.fillRect(0, 0, canvas.width, canvas.height);
  // Drawn in bands with a pause between them: one drawImage of a 24 Mpx diagram blocked the page for about 0.9 s. A worker
  // would need `worker-src` in the Markdown CSP (not weakened). getImageData makes the band draw now, not at the encode.
  // Measured (24 Mpx, test md-view-tools): longest block 895 ms before, about 150-190 ms now.
  const ky = canvas.height / image.height;
  const band = Math.max(1, Math.floor(MD_DIAGRAM_PNG_BAND_PIXELS / canvas.width));
  for (let y = 0; y < canvas.height; y += band) {
    const rows = Math.min(band, canvas.height - y);
    context.drawImage(picture, 0, y / ky, image.width, rows / ky, 0, y, canvas.width, rows);
    context.getImageData(0, y, 1, 1);
    await new Promise((resolve) => setTimeout(resolve, 0));
  }
  return canvas.convertToBlob({ type: 'image/png' });
}

/**
 * Shows "done", "partial" (copy: the text only) or "failed" on a tool for a moment and says it to screen readers.
 * @param {HTMLElement} button
 * @param {'done' | 'partial' | 'failed'} state
 * @param {string} message
 */
function mdDiagramReport(button, state, message) {
  window.clearTimeout(mdDiagramDoneTimers.get(button));
  button.dataset.state = state;
  mdDiagramDoneTimers.set(
    button,
    window.setTimeout(() => button.removeAttribute('data-state'), MD_DIAGRAM_DONE_MS),
  );
  mdAnnounce(message);
}

/**
 * Copy: the diagram as a picture (PNG) and, as text, its Mermaid source. When the clipboard takes no picture, the source only.
 * @param {HTMLElement} host
 * @param {HTMLElement} button
 */
async function mdDiagramCopy(host, button) {
  const svg = mdDiagramSvg(host);
  const source = host.dataset.mermaidSource || '';
  if (!svg) return;
  try {
    let done = false;
    if (typeof ClipboardItem !== 'undefined' && navigator.clipboard && typeof navigator.clipboard.write === 'function') {
      try {
        const png = await mdDiagramPng(svg);
        const item = { 'image/png': png, ...(source ? { 'text/plain': new Blob([source], { type: 'text/plain' }) } : {}) };
        await navigator.clipboard.write([new ClipboardItem(item)]);
        done = true;
      } catch {
        done = false; // no picture on this clipboard: the text below
      }
    }
    if (!done) await mdWriteClipboard(source);
    mdDiagramReport(button, done ? 'done' : 'partial', done ? 'Diagram copied.' : 'The diagram source was copied. A picture could not be copied.');
  } catch {
    mdDiagramReport(button, 'failed', 'The diagram could not be copied.');
  }
}

/**
 * Save as SVG or PNG: the host asks where the file goes and writes it. The Markdown file is not touched.
 * @param {HTMLElement} host
 * @param {'svg' | 'png'} format
 * @param {HTMLElement} button
 */
async function mdDiagramSave(host, format, button) {
  const svg = mdDiagramSvg(host);
  if (!svg) return;
  const index = mdDiagramIndex(host);
  const name = `${(mdState.fileName || 'diagram').replace(/\.[^./\\]*$/, '') || 'diagram'}-diagram-${index}`;
  try {
    if (format === 'svg') {
      post({ type: 'saveDiagram', format, name, data: mdDiagramSvgText(svg).text });
    } else {
      const data = await new Promise((resolve, reject) => {
        const reader = new FileReader();
        reader.onload = () => resolve(String(reader.result).split(',')[1] || '');
        reader.onerror = () => reject(new Error('The PNG could not be read.'));
        mdDiagramPng(svg).then((blob) => reader.readAsDataURL(blob), reject);
      });
      post({ type: 'saveDiagram', format, name, data: /** @type {string} */ (data) });
    }
    mdAnnounce('Choose where to save the diagram.');
  } catch (err) {
    log('warn', `Could not make the ${format.toUpperCase()} image of a diagram: ${mdErrorMessage(err)}`);
    mdDiagramReport(button, 'failed', `The diagram could not be saved as ${format.toUpperCase()}.`);
  }
}

// ----- full screen -----
// An in-page view over the whole preview (the Fullscreen API is not available to a webview): a dialog with the diagram fitted
// to the screen and the same tools. Everything behind it is inert; Escape closes it and the focus returns to the tool that opened it.

/**
 * @param {HTMLElement} host
 * @param {Element | null} opener
 */
function mdDiagramOpenFull(host, opener) {
  const svg = mdDiagramSvg(host);
  if (!svg) return;
  // A copy with fresh ids, so the ids of the page stay unique while both are on screen.
  const picture = mdDiagramPicture(svg.outerHTML, svg.id);
  if (!picture) return;
  mdShowFull('full', picture, opener, host.dataset.mermaidSource || '', mdDiagramIndex(host));
}

/**
 * Opens the full-screen view with a picture in it.
 * @param {'full' | 'image'} place
 * @param {SVGSVGElement | HTMLImageElement} picture
 * @param {Element | null} opener  gets the focus back
 * @param {string} [source]  of a diagram
 * @param {string} [index]  of a diagram
 * @returns {HTMLElement | null}  the stage around the picture
 */
function mdShowFull(place, picture, opener, source = '', index = '') {
  mdDiagramCloseFull();
  const app = mdFrame && mdFrame.app;
  if (!app) return null;
  const { overlay, stage, status } = mdDiagramOverlay(place, source, index);
  stage.append(picture);
  for (const el of [app.querySelector('.md-toolbar'), app.querySelector('.md-body')]) if (el instanceof HTMLElement) el.inert = true;
  app.append(overlay);
  mdDiagramFull = { overlay, opener, status };
  document.addEventListener('keydown', mdDiagramFullOnKeyDown);
  stage.focus();
  mdAnnounce(`${place === 'image' ? 'Image' : 'Diagram'} in full screen. Press Escape to close.`);
  return stage;
}

/**
 * @param {string} svg  drawn by Mermaid
 * @param {string | undefined} id  its render id
 * @returns {SVGSVGElement | null}  a copy with fresh ids, nothing executable, no zoom
 */
function mdDiagramPicture(svg, id) {
  const template = document.createElement('template');
  template.innerHTML = mdFreshSvgIds(svg, id);
  mdHardenSvg(template.content);
  const picture = template.content.firstElementChild;
  if (!(picture instanceof SVGSVGElement)) return null;
  picture.style.removeProperty('transform');
  picture.style.removeProperty('transform-origin');
  return picture;
}

/**
 * One diagram or image over the whole panel with its tools: the full-screen dialog, or (0.2.2) the only content of a diagram tab.
 * @param {MdDiagramPlace} place
 * @param {string} source
 * @param {string} index
 * @returns {{ overlay: HTMLElement, stage: HTMLElement, status: HTMLElement }}  the stage is empty: the caller adds the picture
 */
function mdDiagramOverlay(place, source, index) {
  const what = place === 'image' ? 'Image' : 'Diagram';
  const stage = h('div', {
    class: 'md-diagram-stage',
    tabindex: '0',
    role: 'group',
    'aria-label': what,
    'aria-description': mdDiagramHint(place),
    dataset: { mermaidSource: source, diagramIndex: index },
  });
  const status = h('div', { class: 'fv-sr-only', role: 'status', 'aria-live': 'polite' });
  const role =
    place === 'tab' ? { role: 'region', 'aria-label': `Diagram ${index} of ${mdState.fileName}` } : { role: 'dialog', 'aria-modal': 'true', 'aria-label': `${what}, full screen` };
  const overlay = h('div', { class: 'md-diagram-full', ...role }, stage, mdDiagramToolbar(place), status);
  overlay.addEventListener('click', (event) => {
    if (mdDiagramDrag.suppressClick) {
      mdDiagramDrag.suppressClick = false; // the click that ends a drag, see mdOnClick
      event.preventDefault();
      return;
    }
    const target = event.target instanceof Element ? event.target : null;
    const button = target && target.closest('.md-diagram-btn');
    const link = target && target.closest(MD_LINK_SELECTOR);
    if (button instanceof HTMLElement) {
      event.preventDefault();
      mdDiagramToolClick(button);
    } else if (link) mdDiagramFollowLink(event, link, overlay, status);
  });
  overlay.addEventListener('keydown', mdDiagramOnKeyDown);
  if (place !== 'tab') overlay.addEventListener('keydown', mdDiagramTrapTab);
  overlay.addEventListener('contextmenu', (event) => {
    const selection = document.getSelection();
    // VS Code's own menu has only Cut / Copy / Paste and takes the focus: of use for selected text only.
    if (!selection || selection.isCollapsed || !overlay.contains(selection.anchorNode)) event.preventDefault();
  });
  overlay.addEventListener('focusin', mdDiagramOnFocusIn);
  overlay.addEventListener('pointerdown', mdDiagramOnPointerDown);
  overlay.addEventListener('wheel', mdDiagramOnWheel, { passive: false });
  return { overlay, stage, status };
}

/**
 * A link of the diagram in the full-screen view or in the diagram tab: the link rules of the Preview. A `#heading` is in the
 * Preview behind the full-screen view, which closes; the tab has no document, so it says where the link works.
 * @param {MouseEvent} event
 * @param {Element} link
 * @param {HTMLElement} overlay
 * @param {HTMLElement} status
 */
function mdDiagramFollowLink(event, link, overlay, status) {
  const href = link.getAttribute('href') ?? link.getAttributeNS(MD_XLINK_NS, 'href') ?? '';
  if (!href.trim().startsWith('#')) return mdRouteLink(event, link, overlay, null, mdState.scroll);
  if (mdDiagramFull && !mdDiagramFull.tab) {
    mdDiagramCloseFull();
    if (mdState.article) mdRouteLink(event, link, mdState.article, mdState.toc, mdState.scroll);
    return;
  }
  event.preventDefault();
  status.className = 'md-diagram-note'; // visible for a moment, not only read aloud
  window.clearTimeout(mdDiagramDoneTimers.get(status));
  mdDiagramDoneTimers.set(status, window.setTimeout(() => (status.className = 'fv-sr-only'), MD_STATUS_MS));
  mdAnnounce('This link goes to a heading. It works only in the Markdown Preview.');
}

/** Moves a zoomed diagram so that a link with the focus is in view. @param {HTMLElement} host @param {Element} link */
function mdDiagramShowLink(host, link) {
  const box = host.getBoundingClientRect();
  const at = link.getBoundingClientRect();
  const shift = (/** @type {number} */ lo, /** @type {number} */ hi, /** @type {number} */ min, /** @type {number} */ max) => (lo < min ? min - lo : hi > max ? max - hi : 0);
  mdDiagramPan(host, shift(at.left, at.right, box.left, box.right), shift(at.top, at.bottom, box.top, box.bottom));
}

/** Tab stays inside the full-screen view: the diagram, its links, the tools, and the diagram again. @param {KeyboardEvent} event */
function mdDiagramTrapTab(event) {
  if (event.key !== 'Tab' || !mdDiagramFull) return;
  /** @type {(HTMLElement | SVGElement)[]} */
  const stops = [];
  mdDiagramFull.overlay.querySelectorAll('.md-diagram-stage, .md-diagram-stage a, .md-diagram-btn[tabindex="0"]').forEach((el) => {
    if (el.localName === 'a' && !el.hasAttribute('href') && !el.hasAttributeNS(MD_XLINK_NS, 'href')) return;
    if (el instanceof HTMLElement || el instanceof SVGElement) stops.push(el);
  });
  const at = stops.findIndex((el) => el === document.activeElement);
  const next = (at + (event.shiftKey ? -1 : 1) + stops.length) % stops.length;
  event.preventDefault();
  stops[next].focus({ preventScroll: true });
  if (stops[next].localName === 'a' && stops[0] instanceof HTMLElement) mdDiagramShowLink(stops[0], stops[next]);
}

/** Escape with the focus outside the view (a click on the toolbar padding moves it to the body) also closes it. @param {KeyboardEvent} event */
function mdDiagramFullOnKeyDown(event) {
  if (event.key !== 'Escape' || event.defaultPrevented || !mdDiagramFull) return;
  event.preventDefault();
  mdDiagramCloseFull();
}

/** Closes the full-screen view (also when the preview is disposed) and gives the focus back. */
function mdDiagramCloseFull() {
  const open = mdDiagramFull;
  if (!open) return;
  mdDiagramFull = null;
  document.removeEventListener('keydown', mdDiagramFullOnKeyDown);
  const app = open.overlay.parentElement;
  open.overlay.remove();
  if (app) for (const el of [app.querySelector('.md-toolbar'), app.querySelector('.md-body')]) if (el instanceof HTMLElement) el.inert = false;
  const back = open.opener instanceof HTMLElement && open.opener.isConnected ? open.opener : mdState.view;
  if (back) back.focus({ preventScroll: true });
}

// ----- a diagram in its own tab (0.2.2, M6) -----

/**
 * `diagram`: this webview is the tab of one diagram (openDiagramTab in viewerProvider.ts). It shows the full-screen view, drawn
 * here from the source, so it follows the theme. The tab is a snapshot: an edit of the Markdown text does not change it.
 * @param {Extract<HostMessage, { type: 'diagram' }>} msg
 */
function mdShowDiagramTab(msg) {
  mdState.fileName = msg.fileName;
  const { overlay, stage, status } = mdDiagramOverlay('tab', msg.source, String(msg.index));
  root.replaceChildren(h('div', { class: 'md-app md-diagram-tab' }, overlay));
  mdDiagramFull = { overlay, opener: null, status, tab: true };
  mdMermaid.current = null;
  let shown = '';
  const draw = async () => {
    const theme = mdMermaidTheme();
    if (theme.key === shown) return;
    shown = theme.key;
    const live = () => stage.isConnected && shown === theme.key;
    const result = await mdRenderMermaidSource(msg.source, theme, live);
    if (!result || !live()) return;
    const picture = typeof result.svg === 'string' ? mdDiagramPicture(result.svg, result.id) : null;
    if (!picture) {
      showError({ message: 'The diagram could not be drawn.', detail: result.error, canReopenAsText: false });
      return;
    }
    const refocus = mdDiagramKeepFocus(stage);
    stage.replaceChildren(picture);
    refocus();
    mdDiagramApply(stage); // a new theme keeps the zoom
  };
  mdObserveTheme(() => void draw());
  onDispose(() => (mdDiagramFull = null));
  keepScrollerFocus(stage);
  stage.focus();
  void draw();
}

// ----- diagram height (0.2.2, M5) -----
// The bottom edge of a drawn diagram is a separator: drag it, or press the up and down arrow keys on it. The diagram fills the
// box it gets. The height belongs to this view only: updates of the preview keep it, nothing is written or saved.

const MD_DIAGRAM_HEIGHT_MIN = 40;
const MD_DIAGRAM_HEIGHT_MAX = 4000;
const MD_DIAGRAM_HEIGHT_STEP = 20;
/** The height (px) the user gave a diagram. @type {WeakMap<Element, number>} */
const mdDiagramHeights = new WeakMap();

/** @param {HTMLElement} div  the `.mermaid` box @returns {HTMLElement} */
function mdDiagramResizeHandle(div) {
  const handle = h('div', {
    class: 'md-diagram-resize',
    role: 'separator',
    tabindex: '0',
    title: 'Drag to change the height (Up, Down)',
    'aria-label': 'Diagram height',
    'aria-orientation': 'horizontal',
    'aria-valuemin': MD_DIAGRAM_HEIGHT_MIN,
    'aria-valuemax': MD_DIAGRAM_HEIGHT_MAX,
    'aria-valuenow': MD_DIAGRAM_HEIGHT_MIN, // the real one comes with the layout (mdOnDiagramResize)
  });
  /** @param {number} height */
  const set = (height) => {
    // Room for the tools with their 6 px margins: they wrap to more rows in a narrow panel.
    const tools = div.querySelector(':scope > .md-diagram-tools');
    const min = Math.max(MD_DIAGRAM_HEIGHT_MIN, tools instanceof HTMLElement ? tools.offsetHeight + 12 : 0);
    handle.setAttribute('aria-valuemin', String(min));
    mdDiagramHeights.set(div, Math.round(clamp(height, min, MD_DIAGRAM_HEIGHT_MAX)));
    mdDiagramApplyHeight(div);
    mdDiagramApply(div); // a zoomed diagram stays in its box
  };
  handle.addEventListener('keydown', (event) => {
    const step = event.key === 'ArrowDown' ? MD_DIAGRAM_HEIGHT_STEP : event.key === 'ArrowUp' ? -MD_DIAGRAM_HEIGHT_STEP : 0;
    if (!step || event.ctrlKey || event.metaKey || event.altKey) return;
    event.preventDefault();
    set(div.offsetHeight + step);
  });
  handle.addEventListener('pointerdown', (event) => {
    event.stopPropagation(); // not a drag of the zoomed diagram
    if (event.button !== 0) return;
    event.preventDefault();
    handle.focus({ preventScroll: true });
    const height = parseFloat(getComputedStyle(div).height) || div.offsetHeight;
    const from = { y: event.clientY, height, zoom: div.getBoundingClientRect().height / height || 1 }; // the page can be zoomed
    const move = (/** @type {PointerEvent} */ e) => set(from.height + (e.clientY - from.y) / from.zoom);
    const end = () => {
      handle.removeEventListener('pointermove', move);
      handle.removeEventListener('pointerup', end);
      handle.removeEventListener('pointercancel', end);
    };
    handle.setPointerCapture(event.pointerId);
    handle.addEventListener('pointermove', move);
    handle.addEventListener('pointerup', end);
    handle.addEventListener('pointercancel', end);
  });
  return handle;
}

/** Puts the user's height on a drawn diagram, or on the placeholder of one that is still drawn. @param {HTMLElement} div */
function mdDiagramApplyHeight(div) {
  const height = mdDiagramHeights.get(div);
  if (height === undefined) return;
  if (mdDiagramSvg(div)) div.classList.add('md-diagram-sized');
  else if (!div.classList.contains('md-mermaid-pending')) return; // the error box keeps its own height
  div.style.height = `${height}px`;
}

/**
 * An update replaces blocks: a diagram keeps the height the user gave it when its source is still there, or when its source was
 * edited (then the new diagram in its place gets it).
 * @param {Node[]} removed
 * @param {Node[]} added
 */
function mdDiagramKeepHeights(removed, added) {
  const before = removed.flatMap(mdDiagramsIn);
  if (!before.some((div) => mdDiagramHeights.has(div))) return;
  const after = added.flatMap(mdDiagramsIn);
  /** @param {Element} from @param {Element} to */
  const move = (from, to) => {
    const height = mdDiagramHeights.get(from);
    if (height === undefined || !(to instanceof HTMLElement)) return;
    mdDiagramHeights.set(to, height);
    mdDiagramApplyHeight(to);
  };
  const edited = before.filter((div) => {
    const same = after.findIndex((el) => el.getAttribute('data-mermaid-source') === div.getAttribute('data-mermaid-source'));
    if (same >= 0) move(div, after.splice(same, 1)[0]);
    return same < 0;
  });
  if (edited.length === after.length) edited.forEach((div, i) => move(div, after[i]));
}

// ----- MARKDOWN: IMAGES -----
// (0.2.2, M4) Copy image, Open image (like the menu of VS Code's own preview) and Open full screen: right click, or Enter / Shift+F10 / the Menu key
// on an image. Opening goes to the host as `openLink` with the path of the document, so the link policy decides. Copying
// loads the picture again inside the page (the CSP decides) and never asks the host.

/** @type {{ el: HTMLElement, back: HTMLElement | SVGElement | null, stop: AbortController } | null} */
let mdImageMenu = null;

/** Every image is a tab stop, except in a link (the link is one already). @param {ParentNode} container */
function mdAddImageStops(container) {
  container.querySelectorAll('img').forEach((img) => {
    if (img.closest('a, button, summary, .mermaid')) return;
    img.tabIndex = 0;
    img.setAttribute('aria-keyshortcuts', 'Enter Shift+F10');
    if (!(img.getAttribute('alt') || img.getAttribute('aria-label') || '').trim()) img.setAttribute('aria-label', mdImageName(img));
  });
}

/**
 * (0.2.2) An image that cannot be loaded is hidden and a box says which file it is. Called before the blocks take their nodes: an
 * image can fail before it is in the article, and one at the top level needs a parent, so that its box is part of the block.
 * @param {HTMLElement} holder
 */
function mdWatchMissingImages(holder) {
  holder.querySelectorAll('img').forEach((img) => {
    if (img.hidden || img.closest('.mermaid')) return; // hidden by the document: it stays so
    const place = img.closest('picture') ?? img;
    if (place.parentElement?.hasAttribute('data-md-block')) {
      const wrapper = h('span');
      place.replaceWith(wrapper);
      wrapper.append(place);
    }
    /** @type {HTMLElement | null} */
    let box = null;
    img.addEventListener('error', () => {
      box?.remove();
      box = mdMissingImageBox(img);
      img.hidden = true;
      place.after(box);
      if (mdState.view) mdHoldScroll(mdState.view, mdState.scroll);
    });
    img.addEventListener('load', () => {
      if (!box) return;
      box.remove();
      box = null;
      img.hidden = false;
    });
  });
}

/** @param {HTMLImageElement} img */
function mdMissingImageBox(img) {
  const src = (img.getAttribute('src') || '').trim();
  const original = img.getAttribute('data-src') || '';
  // The path of the document, like mdImageHref: a data-src of raw HTML beside a web address is not it.
  let path = original && mdIsRelativeReference(original) && mdIsResourceUri(img.src) ? original : src;
  if (img.currentSrc && img.currentSrc !== img.src) path = mdResourcePath(img.currentSrc); // the file of <picture> or srcset
  const shown = path.length > 200 ? `${path.slice(0, 98)}...${path.slice(-98)}` : path;
  const why = !path || /^data:/i.test(path) ? 'Image cannot be shown.' : `${/^http:/i.test(path) ? 'Only https images are shown' : 'Image not found or cannot be shown'}: ${shown}`;
  const alt = (img.getAttribute('alt') || '').trim();
  return h('span', { class: 'md-img-missing' }, alt ? h('span', { class: 'md-img-missing-alt' }, alt) : null, alt ? ' \u2013 ' : null, why);
}

/** The path from the folder of the document for a resource address (above the folder: the file name); another address as it is. @param {string} url */
function mdResourcePath(url) {
  if (!mdIsResourceUri(url)) return url;
  const path = url.replace(/[?#].*$/s, '');
  const base = mdx.resourceBase ? new URL(mdx.resourceBase, location.href).href : '';
  return base && path.startsWith(base) ? path.slice(base.length) : path.slice(path.lastIndexOf('/') + 1);
}

/** The name of an image without alt text: its title, else "Image" and the file name. @param {HTMLImageElement} img @returns {string} */
function mdImageName(img) {
  const title = (img.getAttribute('title') || '').trim();
  if (title) return title;
  const src = img.getAttribute('data-src') || img.getAttribute('src') || '';
  let file = /^data:/i.test(src) ? '' : src.replace(/[?#].*$/s, '').replace(/^.*[\\/]/s, '');
  try {
    file = decodeURIComponent(file);
  } catch {
    // malformed escape: the name as written
  }
  return `Image ${file}`.trim();
}

/** @param {HTMLElement} view */
function mdWatchImages(view) {
  view.addEventListener('contextmenu', (event) => {
    const img = event.target instanceof HTMLImageElement ? mdImageOf(event.target) : null;
    if (!img) return; // VS Code's own menu
    event.preventDefault();
    mdImageOpenMenu(img, event.clientX, event.clientY);
  });
  view.addEventListener('keydown', (event) => {
    const menuKey = event.key === 'ContextMenu' || (event.key === 'F10' && event.shiftKey);
    if (!menuKey && !(event.key === 'Enter' && event.target instanceof HTMLImageElement)) return;
    const img = mdImageOf(event.target);
    if (!img) return;
    event.preventDefault();
    const box = img.getBoundingClientRect();
    mdImageOpenMenu(img, Math.max(box.left, 0) + 8, Math.max(box.top, 0) + 8);
  });
}

/** The image a menu is asked for: the target, or the only image of a link or a summary that has the focus. @param {EventTarget | null} target @returns {HTMLImageElement | null} */
function mdImageOf(target) {
  if (!(target instanceof Element) || !mdState.article || !mdState.article.contains(target) || target.closest('.mermaid')) return null;
  const images = target.matches('a, summary') ? target.querySelectorAll('img') : [target];
  const img = images.length === 1 || !(target.textContent || '').trim() ? images[0] : null;
  return img instanceof HTMLImageElement && !img.hidden ? img : null;
}

/**
 * What "Open image" sends: the path as written in the document (`data-src` of the renderer, only when the image really shows a
 * file of this webview), else the address. '' for an image inside the document (data:).
 * @param {HTMLImageElement} img
 */
function mdImageHref(img) {
  const src = (img.getAttribute('src') || '').trim();
  const original = img.getAttribute('data-src') || '';
  // <picture> or srcset shows another file: its path in the document is not known here, only a web address can be opened.
  if (img.currentSrc && img.currentSrc !== img.src) return /^https?:/i.test(img.currentSrc) && !mdIsResourceUri(img.currentSrc) ? img.currentSrc : '';
  if (original && mdIsRelativeReference(original) && mdIsResourceUri(img.src)) return original;
  return /^data:/i.test(src) ? '' : src;
}

/**
 * @param {HTMLImageElement} img
 * @param {number} x
 * @param {number} y
 */
function mdImageOpenMenu(img, x, y) {
  mdImageCloseMenu();
  const href = mdImageHref(img);
  /** @param {string} label @param {() => void} run */
  const item = (label, run) =>
    h('button', { class: 'fv-menu-item', type: 'button', role: 'menuitem', onclick: () => (mdImageCloseMenu(true), run()) }, h('span', { class: 'fv-menu-label' }, label));
  const items = [item('Copy image', () => void mdImageCopy(img))];
  if (href) items.push(item(/^https?:/i.test(href) ? 'Open image in browser' : 'Open image', () => post({ type: 'openLink', href })));
  items.push(item('Open full screen', () => mdImageOpenFull(img)));
  const menu = h('div', { class: 'fv-menu', role: 'menu', 'aria-label': 'Image menu' }, ...items);
  menu.addEventListener('contextmenu', (event) => event.preventDefault()); // the Menu key: the browser's event comes after ours
  menu.addEventListener('keydown', (event) => {
    const at = items.findIndex((el) => el === document.activeElement);
    const next = { ArrowDown: at + 1, ArrowUp: at - 1 + items.length, Home: 0, End: items.length - 1 }[event.key];
    if (event.key === 'Escape' || event.key === 'Tab') mdImageCloseMenu(true);
    else if (event.key === 'Enter' && event.repeat) void 0; // still the key press that opened the menu
    else if (next !== undefined) items[next % items.length].focus();
    else return;
    event.preventDefault();
    event.stopPropagation();
  });
  menu.addEventListener('focusout', (event) => {
    if (!(event.relatedTarget instanceof Node && menu.contains(event.relatedTarget))) mdImageCloseMenu();
  });
  /** @type {HTMLElement | SVGElement} */
  const back = img.closest('a, summary') ?? img;
  const stop = new AbortController();
  mdImageMenu = { el: menu, back, stop };
  root.append(menu);
  // The image moves away. The position is compared: the scroll event of the Tab press before can come late.
  const view = mdState.view;
  const top = view ? view.scrollTop : 0;
  view?.addEventListener('scroll', () => view.scrollTop !== top && mdImageCloseMenu(true), { signal: stop.signal });
  menu.style.left = `${clamp(x, 4, Math.max(4, window.innerWidth - menu.offsetWidth - 4))}px`;
  menu.style.top = `${clamp(y, 4, Math.max(4, window.innerHeight - menu.offsetHeight - 4))}px`;
  items[0].focus({ preventScroll: true });
}

/** @param {boolean} [focusBack]  give the focus back to the image (or its link) */
function mdImageCloseMenu(focusBack = false) {
  const open = mdImageMenu;
  if (!open) return;
  mdImageMenu = null; // first: removing the focused menu fires its focusout
  open.stop.abort();
  open.el.remove();
  if (focusBack) (open.back && open.back.isConnected ? open.back : mdState.view)?.focus({ preventScroll: true });
}

/**
 * (0.2.2) The image in the full-screen view of the diagrams. A new element with the address that is shown and the text only:
 * nothing else of the document (style, size, events) comes along, and the CSP decides again.
 * @param {HTMLImageElement} img
 */
function mdImageOpenFull(img) {
  const picture = new Image();
  picture.alt = (img.getAttribute('alt') || '').trim() || mdImageName(img);
  picture.draggable = false; // a drag moves the image
  const stage = mdShowFull('image', picture, img.closest('a, summary') ?? img);
  if (!stage) return;
  picture.addEventListener('load', () => mdDiagramApply(stage));
  picture.addEventListener('error', () => {
    if (!stage.isConnected) return;
    mdDiagramCloseFull();
    mdFlash('The image could not be shown.');
  });
  picture.src = img.currentSrc || img.src;
}

/**
 * Copies the image as a picture (PNG). A remote image whose server does not allow it: its address, as text.
 * @param {HTMLImageElement} img
 */
async function mdImageCopy(img) {
  const src = img.currentSrc || img.src;
  try {
    const png = await mdImagePng(img, src);
    await navigator.clipboard.write([new ClipboardItem({ 'image/png': png })]);
    mdFlash('Image copied.');
  } catch (err) {
    log('info', `Could not copy an image as a picture: ${mdErrorMessage(err)}`);
    if (!/^https?:/i.test(src) || mdIsResourceUri(src)) return mdFlash('The image could not be copied.');
    try {
      await mdWriteClipboard(src);
      mdFlash('The picture could not be copied. Its address was copied.');
    } catch {
      mdFlash('The image could not be copied.');
    }
  }
}

/**
 * @param {HTMLImageElement} img
 * @param {string} src
 * @returns {Promise<Blob>}
 */
async function mdImagePng(img, src) {
  // Loaded again with CORS: the canvas of an image from another origin cannot be read otherwise. VS Code allows it for local files.
  const picture = new Image();
  picture.crossOrigin = 'anonymous';
  await new Promise((resolve, reject) => {
    picture.onload = resolve;
    picture.onerror = () => reject(new Error('The image could not be loaded for a copy.'));
    picture.src = src;
  });
  const width = picture.naturalWidth || img.width || 1;
  const height = picture.naturalHeight || img.height || 1;
  const scale = Math.min(1, MD_DIAGRAM_PNG_MAX_SIDE / Math.max(width, height), Math.sqrt(MD_DIAGRAM_PNG_MAX_PIXELS / (width * height)));
  const canvas = new OffscreenCanvas(Math.max(1, Math.round(width * scale)), Math.max(1, Math.round(height * scale)));
  const context = canvas.getContext('2d');
  if (!context) throw new Error('No canvas.');
  context.drawImage(picture, 0, 0, canvas.width, canvas.height);
  return canvas.convertToBlob({ type: 'image/png' });
}

// ----- MARKDOWN: CODE COPY -----
// A copy button copies exactly the code that is shown (no pastejacking): only the buttons this section made count, each
// copies its own <code> as rendered (innerText: no display:none / hidden / closed <details> text), and a code block of
// the document keeps no attribute or class that could hide, shrink, recolour or move part of its text while it is still
// rendered (GitHub's sanitizer removes these too).

/** @type {WeakMap<HTMLButtonElement, number>} */
const mdCopyTimers = new WeakMap();
/** Copy buttons made by mdAddCopyButtons -> the <code> each one copies. @type {WeakMap<HTMLButtonElement, HTMLElement>} */
const mdCopySources = new WeakMap();
/** Wrappers made by mdAddCopyButtons. @type {WeakSet<Element>} */
const mdCodeBlocks = new WeakSet();
/** (0.2.2) Wrap buttons made by mdSetCodeWrapButton -> their wrapper. @type {WeakMap<Element, Element>} */
const mdWrapBlocks = new WeakMap();
/** Attributes kept on a code block (the <pre> and everything in it); `class` is filtered with MD_CODE_CLASS_RE. */
const MD_CODE_ATTR_RE = /^(?:href|title|lang|id|name|open|hidden|data-[^\s=]+)$/i;
/** highlight.js classes (tokens, sub-scopes such as `title function_`, the language). */
const MD_CODE_CLASS_RE = /^(?:hljs(?:-[\w-]+)?|language-\S+|[a-z]+_+)$/;

/**
 * Sanitized document content: code blocks that get a copy button keep only MD_CODE_ATTR_RE attributes and
 * highlight.js classes (no `style`, `color`, `size`, stylesheet classes such as fv-sr-only), and buttons of the document
 * lose the copy button look (they copy nothing, see mdOnClick).
 * @param {ParentNode} container
 */
function mdHardenCodeBlocks(container) {
  container.querySelectorAll('pre').forEach((pre) => {
    if (!pre.querySelector(':scope > code')) return;
    for (const el of [pre, ...Array.from(pre.querySelectorAll('*'))]) {
      for (const attr of Array.from(el.attributes)) {
        if (attr.name === 'class') {
          const kept = Array.from(el.classList).filter((name) => MD_CODE_CLASS_RE.test(name));
          if (kept.length) el.setAttribute('class', kept.join(' '));
          else el.removeAttribute('class');
        } else if (!MD_CODE_ATTR_RE.test(attr.name)) {
          el.removeAttribute(attr.name);
        }
      }
    }
  });
  container.querySelectorAll('.md-copy-button, .md-wrap-button').forEach((el) => el.classList.remove('md-copy-button', 'md-wrap-button'));
}

/**
 * Copy button states: visible label (`data-label`, drawn by CSS as generated content, so it is never part of a text
 * selection, a copy or find-in-page), accessible name, and what the live region announces.
 */
const MD_COPY_STATES = {
  idle: { label: 'Copy', name: 'Copy code', announce: '' },
  copied: { label: 'Copied', name: 'Copied', announce: 'Code copied to the clipboard.' },
  failed: { label: 'Copy failed', name: 'Copy failed', announce: 'The code could not be copied.' },
};

/**
 * Wraps every `pre > code` block and adds a copy button next to it (outside the horizontally scrolling <pre>).
 * @param {ParentNode} container
 */
function mdAddCopyButtons(container) {
  container.querySelectorAll('pre > code').forEach((el) => {
    const code = /** @type {HTMLElement} */ (el);
    const pre = code.parentElement;
    const parent = pre && pre.parentElement;
    if (!pre || !parent || mdCodeBlocks.has(parent)) return; // the first <code> of a <pre> only
    if (pre.closest('table.front-matter')) return; // raw YAML values: no copy affordance inside the metadata table
    const block = h('div', { class: 'md-code-block' });
    mdCodeBlocks.add(block);
    parent.insertBefore(block, pre);
    const button = /** @type {HTMLButtonElement} */ (h('button', { class: 'md-copy-button', type: 'button', title: 'Copy code' }));
    mdSetCopyState(button, MD_COPY_STATES.idle);
    mdCopySources.set(button, code);
    const tools = h('div', { class: 'md-code-tools' }, button);
    mdSetToolsRoom(tools);
    block.append(pre, tools);
  });
}

/**
 * (0.2.2) The pointer or the focus comes into a code block: it gets its wrap button if a line does not fit. Not made with the
 * block: a large file has thousands of them. The focus of the keyboard is on the code (it scrolls) before it is on the buttons.
 * @param {Event} event
 */
function mdOfferCodeWrap(event) {
  const block = event.target instanceof Element ? event.target.closest('.md-code-block') : null;
  const pre = block && mdCodeBlocks.has(block) && block.querySelector(':scope > pre');
  if (block && pre) mdSetCodeWrapButton(block, block.classList.contains('md-code-wrap') || pre.scrollWidth > pre.clientWidth);
}

/** @param {Element} block  a wrapper of mdAddCopyButtons @param {boolean} shown */
function mdSetCodeWrapButton(block, shown) {
  const tools = block.querySelector(':scope > .md-code-tools');
  let wrap = tools && tools.querySelector('.md-wrap-button');
  if (!tools || (!wrap && !shown)) return;
  if (!wrap) {
    wrap = h('button', { class: 'md-wrap-button', type: 'button', title: 'Wrap long lines', 'aria-label': 'Wrap long lines' });
    mdWrapBlocks.set(wrap, block);
    tools.prepend(wrap);
  }
  wrap.setAttribute('aria-pressed', String(block.classList.contains('md-code-wrap')));
  if (wrap instanceof HTMLElement && (shown || wrap !== document.activeElement)) wrap.hidden = !shown;
}

/** @param {Element} block  a wrapper of mdAddCopyButtons @param {boolean} on */
function mdSetCodeWrap(block, on) {
  block.classList.toggle('md-code-wrap', on);
  mdSetCodeWrapButton(block, true);
}

/** Wraps or unwraps the long lines of a code block, in this view only. The line at the top of the view stays there. @param {Element} block */
function mdToggleCodeWrap(block) {
  const view = mdState.view;
  const pre = block.querySelector('pre');
  if (!view || !pre) return;
  const box = pre.getBoundingClientRect();
  const top = view.getBoundingClientRect().top;
  const at = box.top < top ? document.caretPositionFromPoint(Math.max(box.left, 0) + 12, top + 3) : null;
  const text = at && at.offsetNode instanceof Text && at.offsetNode.data && pre.contains(at.offsetNode) ? at.offsetNode : null;
  // One character, not an empty range: that has no box on a blank line, and at a soft wrap it is on the row before.
  const held = document.createRange();
  if (at && text) {
    const start = Math.min(at.offset, text.data.length - 1);
    held.setStart(text, start);
    held.setEnd(text, start + 1);
  }
  const rowTop = () => Array.from(held.getClientRects()).pop()?.top ?? 0;
  const before = rowTop();
  mdSetCodeWrap(block, !block.classList.contains('md-code-wrap'));
  view.scrollTop += rowTop() - before;
}

/**
 * An update replaces blocks: a code block that was wrapped stays wrapped when its code is still there, or when only the code
 * was edited (then the block in its place). Equal blocks are matched in their order, each one once.
 * @param {Node[]} removed
 * @param {Node[]} added
 */
function mdKeepCodeWrap(removed, added) {
  const blocksIn = (/** @type {Node[]} */ nodes) =>
    nodes.flatMap((node) => (node instanceof Element ? [node, ...Array.from(node.querySelectorAll('.md-code-block'))] : [])).filter((el) => mdCodeBlocks.has(el));
  const before = blocksIn(removed);
  if (!before.some((block) => block.classList.contains('md-code-wrap'))) return;
  const after = blocksIn(added);
  const oldText = before.map((block) => block.textContent);
  const newText = after.map((block) => block.textContent);
  const inPlace = before.length === after.length;
  /** @type {(number | undefined)[]} index in `before` -> index in `after` */
  const match = [];
  const used = new Set();
  const take = (/** @type {number} */ i, /** @type {number} */ at) => {
    if (match[i] !== undefined || at < 0 || used.has(at)) return;
    match[i] = at;
    used.add(at);
  };
  if (inPlace) oldText.forEach((text, i) => text === newText[i] && take(i, i));
  oldText.forEach((text, i) => match[i] === undefined && take(i, newText.findIndex((other, at) => other === text && !used.has(at))));
  if (inPlace) oldText.forEach((_, i) => take(i, i));
  match.forEach((at, i) => at !== undefined && before[i].classList.contains('md-code-wrap') && mdSetCodeWrap(after[at], true));
}

/**
 * @param {HTMLButtonElement} button
 * @param {{ label: string, name: string }} state
 */
function mdSetCopyState(button, state) {
  button.dataset.label = state.label;
  button.setAttribute('aria-label', state.name);
}

/**
 * @param {HTMLButtonElement} button
 */
async function mdCopyCode(button) {
  const code = mdCopySources.get(button);
  if (!code) return;
  let ok = true;
  try {
    // innerText of an element that is not rendered is its whole textContent: copy nothing then.
    if (!code.getClientRects().length) throw new Error('The code block is not shown.');
    await mdWriteClipboard(code.innerText.replace(/\n$/, ''));
  } catch {
    ok = false;
  }
  const state = ok ? MD_COPY_STATES.copied : MD_COPY_STATES.failed;
  mdSetCopyState(button, state);
  mdAnnounce(state.announce);
  button.classList.toggle('is-copied', ok);
  button.classList.toggle('is-failed', !ok);
  window.clearTimeout(mdCopyTimers.get(button));
  mdCopyTimers.set(
    button,
    window.setTimeout(() => {
      mdSetCopyState(button, MD_COPY_STATES.idle);
      button.classList.remove('is-copied', 'is-failed');
    }, MD_COPY_FEEDBACK_MS),
  );
}

/**
 * Announces a short status to screen readers through the view's polite live region (cleared first, so the same
 * message is announced again on the next copy).
 * @param {string} text
 */
function mdAnnounce(text) {
  const status = mdDiagramFull ? mdDiagramFull.status : mdState.status;
  if (!status || !text) return;
  status.textContent = '';
  window.setTimeout(() => {
    if (status.isConnected) status.textContent = text;
  }, 50);
}

/**
 * navigator.clipboard first; falls back to execCommand('copy') when the async API is unavailable or refused.
 * @param {string} text
 */
async function mdWriteClipboard(text) {
  if (navigator.clipboard && typeof navigator.clipboard.writeText === 'function') {
    try {
      await navigator.clipboard.writeText(text);
      return;
    } catch {
      // fall through
    }
  }
  const active = document.activeElement;
  const area = document.createElement('textarea');
  area.value = text;
  area.setAttribute('readonly', '');
  area.style.position = 'fixed';
  area.style.top = '0';
  area.style.left = '0';
  area.style.opacity = '0';
  document.body.append(area);
  area.select();
  const ok = document.execCommand('copy');
  area.remove();
  if (active instanceof HTMLElement) active.focus({ preventScroll: true });
  if (!ok) throw new Error('Copy command was rejected.');
}

// ----- MARKDOWN: TASK LISTS -----
// A task checkbox edits the source: `toggleTask` {line, checked, version of the article clicked in}, answered by the
// host with `toggleTaskResult` (applied or refused, and the document version after it). One toggle is in flight at a
// time; clicks meanwhile are queued (one per line, latest wins) and sent once the article on screen is as new as the
// document. A queued click is only replayed on a newer article when every version step in between came from our own
// applied toggles (they move no line); after any other change it is dropped, since its line may now be another task.
// Whatever happens, every checkbox shows the document's state (defaultChecked) plus the clicks still pending.
// Only the renderer's task checkboxes count: raw-HTML inputs arrive disabled (markdown.ts) and inputs inside a
// diagram (mermaid HTML labels) are ignored.

const mdTasks = {
  /** Toggle posted to the host, waiting for its toggleTaskResult. @type {MdToggle | null} */
  inflight: null,
  /** Toggles clicked while another was pending; one entry per line, latest click wins. @type {MdToggle[]} */
  queue: [],
  /** Applied toggles whose rendering has not arrived yet (still shown as clicked). @type {MdToggle[]} */
  confirmed: [],
  /** The host's document version after the last answered toggle: queued toggles wait for an article this new. */
  awaitVersion: 0,
  /** Document versions made by our own applied toggles (a checkbox edit moves no line). @type {Set<number>} */
  ownVersions: new Set(),
  timer: 0,
};

/** Task checkboxes disabled because the document is read-only (mdSetTasksReadOnly). @type {WeakSet<HTMLInputElement>} */
const mdReadOnlyTasks = new WeakSet();
const MD_READ_ONLY_TASK_TITLE = 'Read-only document';

/**
 * A checkbox the renderer produced for a task item (not raw HTML: disabled; not part of a diagram). A read-only
 * document's task checkboxes are disabled too, but still count (they show the document's state).
 * @param {Element} el
 * @returns {el is HTMLInputElement}
 */
function mdIsTaskCheckbox(el) {
  return (
    el instanceof HTMLInputElement &&
    el.classList.contains('task-list-item-checkbox') &&
    el.hasAttribute('data-line') &&
    (!el.disabled || mdReadOnlyTasks.has(el)) &&
    !el.closest('.mermaid, svg')
  );
}

/**
 * A read-only document (mdState.readOnly) shows its task checkboxes disabled, like GitHub's read-only task lists: a
 * click cannot change it. They are enabled again when an update says the document can be edited.
 * @param {ParentNode} container
 */
function mdSetTasksReadOnly(container) {
  const readOnly = mdState.readOnly;
  for (const input of mdTaskCheckboxes(container)) {
    if (mdReadOnlyTasks.has(input) === readOnly) {
      if (readOnly) input.title = mdState.readOnlyReason || MD_READ_ONLY_TASK_TITLE; // the reason can change while still read-only
      continue;
    }
    input.disabled = readOnly;
    if (readOnly) {
      mdReadOnlyTasks.add(input);
      input.title = mdState.readOnlyReason || MD_READ_ONLY_TASK_TITLE;
    } else {
      mdReadOnlyTasks.delete(input);
      input.removeAttribute('title');
    }
  }
}

/**
 * @param {Event} event
 */
function mdOnChange(event) {
  const input = event.target;
  if (!(input instanceof HTMLInputElement) || !mdIsTaskCheckbox(input)) return;
  const article = mdState.article;
  if (!article || !article.contains(input)) return;
  if (mdState.readOnly) {
    input.checked = input.defaultChecked; // read-only document: nothing to edit
    return;
  }
  const line = mdTaskLine(input);
  if (line === null) {
    input.checked = input.defaultChecked; // not mapped to a source line: nothing to edit
    return;
  }
  // The version of the article the checkbox belongs to (its line numbers), not the latest received one.
  mdRequestToggle({ line, checked: input.checked, version: Number(article.dataset.version) });
}

/**
 * The checkbox's own data-line (the renderer always writes it).
 * @param {HTMLInputElement} input
 * @returns {number | null}
 */
function mdTaskLine(input) {
  const raw = input.getAttribute('data-line');
  const line = raw === null || raw.trim() === '' ? NaN : Number(raw);
  return Number.isInteger(line) && line >= 0 ? line : null;
}

/**
 * Sends the toggle now, or queues it while another one is pending or the article on screen is older than the document.
 * @param {MdToggle} toggle
 */
function mdRequestToggle(toggle) {
  if (!mdTasks.inflight && toggle.version >= mdTasks.awaitVersion) {
    mdPostToggle(toggle);
    return;
  }
  mdTasks.queue = mdTasks.queue.filter((t) => t.line !== toggle.line);
  mdTasks.queue.push(toggle);
}

/**
 * @param {MdToggle} toggle
 */
function mdPostToggle(toggle) {
  mdTasks.inflight = toggle;
  post({ type: 'toggleTask', line: toggle.line, checked: toggle.checked, version: toggle.version });
  window.clearTimeout(mdTasks.timer);
  mdTasks.timer = window.setTimeout(mdOnToggleTimeout, MD_TOGGLE_TIMEOUT_MS);
}

/**
 * `toggleTaskResult`: settles the in-flight toggle. Applied: shown as clicked until its rendering arrives (it may
 * already have: VS Code reports the document change before the edit's completion). Refused: the checkbox shows the
 * document's state again at once; the click is not retried (the document changed under it, or it was not a task).
 * @param {MdToggleResult} msg
 */
function mdOnToggleResult(msg) {
  const toggle = mdTasks.inflight;
  if (!toggle || toggle.line !== msg.line || toggle.version !== msg.version) return; // late answer (timed out)
  window.clearTimeout(mdTasks.timer);
  mdTasks.inflight = null;
  const documentVersion = Number.isFinite(msg.documentVersion) ? msg.documentVersion : toggle.version;
  if (msg.applied) {
    if (documentVersion > toggle.version) mdTasks.ownVersions.add(toggle.version + 1);
    mdTasks.confirmed.push({ ...toggle, version: documentVersion });
  } else {
    log('info', `toggleTask (line ${msg.line}, version ${msg.version}) was not applied: ${msg.reason || 'refused'}.`);
  }
  mdTasks.awaitVersion = Math.max(mdTasks.awaitVersion, documentVersion);
  if (mdState.article) mdTasksAfterRender(mdState.article);
}

/**
 * Called whenever an article becomes current and after every toggle answer: sends the next queued toggle when the
 * article is as new as the document, then makes every checkbox show the document's state plus the pending clicks.
 * @param {HTMLElement} article
 */
function mdTasksAfterRender(article) {
  const version = Number(article.dataset.version);
  mdSetTasksReadOnly(article);
  if (mdState.readOnly) mdTasks.queue = []; // the document became read-only: queued clicks cannot be applied
  mdTasks.confirmed = mdTasks.confirmed.filter((t) => t.version > version); // rendered now: the source says so
  if (!mdTasks.inflight && version >= mdTasks.awaitVersion) {
    while (!mdTasks.inflight && mdTasks.queue.length) {
      const next = /** @type {MdToggle} */ (mdTasks.queue.shift());
      if (!mdTasksLinesKept(next.version, version)) {
        log('info', `toggleTask (line ${next.line}) dropped: the document changed since the click.`);
        continue;
      }
      const input = mdFindTaskCheckbox(article, next.line);
      if (!input || input.defaultChecked === next.checked) continue; // gone, or the source already says so
      mdPostToggle({ ...next, version });
    }
    if (!mdTasks.inflight && !mdTasks.queue.length && !mdTasks.confirmed.length) mdTasks.ownVersions.clear();
  }
  for (const input of mdTaskCheckboxes(article)) input.checked = input.defaultChecked;
  const pending = [...mdTasks.confirmed, ...(mdTasks.inflight ? [mdTasks.inflight] : []), ...mdTasks.queue];
  for (const toggle of pending) {
    const input = mdFindTaskCheckbox(article, toggle.line);
    if (input) input.checked = toggle.checked;
  }
}

/**
 * True when line numbers seen at version `from` are still valid at version `to`: every version in between was made
 * by one of our own task toggles.
 * @param {number} from
 * @param {number} to
 */
function mdTasksLinesKept(from, to) {
  for (let v = from + 1; v <= to; v++) if (!mdTasks.ownVersions.has(v)) return false;
  return true;
}

/** No answer for the posted toggle (host gone or too old to answer): show the document's state again. */
function mdOnToggleTimeout() {
  const lost = mdTasks.inflight;
  mdResetTasks();
  if (mdState.article) mdTasksAfterRender(mdState.article);
  if (lost) {
    log('warn', `toggleTask (line ${lost.line}, version ${lost.version}) was not answered; reverted.`);
  }
}

function mdResetTasks() {
  window.clearTimeout(mdTasks.timer);
  mdTasks.inflight = null;
  mdTasks.queue = [];
  mdTasks.confirmed = [];
  mdTasks.awaitVersion = 0;
  mdTasks.ownVersions.clear();
}

/**
 * The renderer's task checkboxes in `container`.
 * @param {ParentNode} container
 * @returns {HTMLInputElement[]}
 */
function mdTaskCheckboxes(container) {
  return Array.from(container.querySelectorAll('input.task-list-item-checkbox')).filter(mdIsTaskCheckbox);
}

/**
 * @param {ParentNode} container
 * @param {number} line
 * @returns {HTMLInputElement | null}
 */
function mdFindTaskCheckbox(container, line) {
  for (const el of container.querySelectorAll(`input.task-list-item-checkbox[data-line="${line}"]`)) {
    if (mdIsTaskCheckbox(el)) return el;
  }
  return null;
}

// ----- MARKDOWN: LINKS & ANCHORS -----

/** Elements whose activation navigates: HTML and SVG links, image-map areas (the sanitizer also removes those). */
const MD_LINK_SELECTOR = 'a, area';
const MD_XLINK_NS = 'http://www.w3.org/1999/xlink';
/** Same rule as markdown.ts: a reference with a scheme (or a drive letter) is not relative. */
const MD_SCHEME_RE = /^[a-z][a-z0-9+.-]*:/i;
/**
 * Where the renderer's resolved media links point: webview resource URIs (asWebviewUri), served from the origin of
 * this very script, or from another *.vscode-resource.vscode-cdn.net host (e.g. a remote authority).
 */
const MD_RESOURCE_ORIGIN = mdScriptOrigin();
const MD_RESOURCE_HOST_RE = /\.vscode-resource\.vscode-cdn\.net$/i;

/** Origin this script was loaded from ('' if unknown or opaque: then only the resource host pattern applies). */
function mdScriptOrigin() {
  try {
    const origin = new URL(import.meta.url).origin;
    return origin === 'null' ? '' : origin;
  } catch {
    return '';
  }
}

/**
 * Delegated click/auxclick handler of the markdown view: copy buttons and links.
 * @param {MouseEvent} event
 */
function mdOnClick(event) {
  const target = event.target instanceof Element ? event.target : null;
  if (!target) return;
  if (event.type === 'click') {
    if (mdDiagramDrag.suppressClick) {
      mdDiagramDrag.suppressClick = false; // the click that ends a drag of a zoomed diagram
      event.preventDefault();
      return;
    }
    const tool = target.closest('.md-diagram-btn');
    if (tool instanceof HTMLElement && mdDiagramButtons.has(tool) && mdState.view && mdState.view.contains(tool)) {
      event.preventDefault();
      mdDiagramToolClick(tool);
      return;
    }
    const button = target.closest('.md-copy-button');
    if (button instanceof HTMLButtonElement && mdCopySources.has(button) && mdState.view && mdState.view.contains(button)) {
      event.preventDefault();
      void mdCopyCode(button);
      return;
    }
    const wrap = target.closest('.md-wrap-button');
    const code = wrap && mdWrapBlocks.get(wrap);
    if (code && mdState.view && mdState.view.contains(code)) {
      event.preventDefault();
      mdToggleCodeWrap(code);
      return;
    }
  } else if (event.button !== 1) {
    return; // auxclick: only the middle button opens links
  }
  const link = target.closest(MD_LINK_SELECTOR);
  const article = mdState.article;
  if (link && article && article.contains(link)) mdRouteLink(event, link, article, mdState.toc, mdState.scroll);
}

/**
 * `#fragment` scrolls inside `scope`; anything else goes to the host as `openLink`, which applies the scheme policy.
 * The click is consumed: the webview itself never navigates, and VS Code's own link handler (on the content window,
 * it ignores defaultPrevented) must not open the link a second time, possibly at a different URL.
 * @param {MouseEvent} event
 * @param {Element} link `<a>` (HTML or SVG) or `<area>`
 * @param {HTMLElement} scope
 * @param {MdTocEntry[] | null} toc
 * @param {MdScrollKeeper} keeper
 */
function mdRouteLink(event, link, scope, toc, keeper) {
  event.preventDefault();
  event.stopPropagation();
  const target = mdLinkTarget(link);
  if (target.startsWith('#')) {
    const go = () => mdScrollToFragment(scope, target.slice(1), toc, keeper);
    if (scope === mdState.article) mdJump(go);
    else go();
  } else if (target) post({ type: 'openLink', href: target });
}

/**
 * What a click on the link opens: `#fragment`, or the address for the host. '' for a plain named anchor.
 * @param {Element} link
 */
function mdLinkTarget(link) {
  // SVG links (e.g. inside an inline <svg>) may still use the legacy xlink:href attribute.
  const href = (link.getAttribute('href') ?? link.getAttributeNS(MD_XLINK_NS, 'href') ?? '').trim();
  return href.startsWith('#') ? href : (mdOriginalHref(link, href) ?? href);
}

/**
 * The link's `data-href` when it is the renderer's: markdown.ts keeps the relative path of a link in `data-href` and
 * leaves the href as that path or, for media files, makes it the webview resource URI of the path. Any other
 * combination (e.g. raw HTML `<a href="https://a.example/" data-href="vscode:…">`) is ignored: a link always opens
 * what its href shows.
 * @param {Element} link
 * @param {string} href trimmed href
 * @returns {string | null}
 */
function mdOriginalHref(link, href) {
  const original = (link.getAttribute('data-href') || '').trim();
  if (!original || !mdIsRelativeReference(original)) return null;
  return original === href || mdIsResourceUri(href) ? original : null;
}

/**
 * Mirrors markdown.ts isRelativeReference: no scheme, not protocol-relative, not a fragment / query only.
 * @param {string} href
 */
function mdIsRelativeReference(href) {
  return !/^[#?]/.test(href) && !href.startsWith('//') && !href.startsWith('\\\\') && !MD_SCHEME_RE.test(href);
}

/**
 * True for an absolute webview resource URI (what resolveResource makes of a relative media path).
 * @param {string} href
 */
function mdIsResourceUri(href) {
  if (!MD_SCHEME_RE.test(href)) return false;
  try {
    const url = new URL(href);
    return (MD_RESOURCE_ORIGIN !== '' && url.origin === MD_RESOURCE_ORIGIN) || MD_RESOURCE_HOST_RE.test(url.hostname);
  } catch {
    return false;
  }
}

/**
 * (0.2.2) While the pointer is over a link, its tooltip shows the address that a click opens, after the author's own titles
 * (they cannot hide it); a footnote number shows its note. Set only then and taken back, so a link reached with Tab is read as before.
 * @param {HTMLElement} view
 */
function mdWatchLinks(view) {
  /** @type {Element | null} */
  let over = null;
  /** @type {(() => void)[]} */
  let undo = [];
  const show = (/** @type {Element | null} */ link) => {
    if (link === over) return;
    for (const back of undo) back();
    undo = [];
    over = link;
    const text = link ? mdLinkTip(link) : '';
    if (!link || !text) return;
    const tip = (/** @type {string | null} */ title) => {
      const own = mdCut((title ?? '').replace(/\s+/g, ' ').trim(), 200);
      return own ? `${own}\n${text}` : text;
    };
    for (const el of [link, ...link.querySelectorAll('[title]')]) {
      const title = el.getAttribute('title');
      el.setAttribute('title', tip(title));
      undo.push(() => (title === null ? el.removeAttribute('title') : el.setAttribute('title', title)));
    }
    // In an SVG the tooltip is the nearest <title> element, not the attribute.
    if (link instanceof SVGElement && !link.querySelector('title')) {
      const own = document.createElementNS(link.namespaceURI, 'title');
      link.prepend(own);
      undo.push(() => own.remove());
    }
    for (const el of link.querySelectorAll('title')) {
      const title = el.textContent;
      el.textContent = tip(title);
      undo.push(() => (el.textContent = title));
    }
  };
  view.addEventListener('pointerover', (event) => {
    const link = event.target instanceof Element ? event.target.closest(MD_LINK_SELECTOR) : null;
    show(link && mdState.article?.contains(link) && !link.closest('.mermaid') ? link : null);
  });
  view.addEventListener('pointerleave', () => show(null));
}

/** @param {Element} link */
function mdLinkTip(link) {
  const target = mdLinkTarget(link);
  const note = target.startsWith('#') && link.closest('.footnote-ref') ? mdState.article?.querySelector(`#${CSS.escape(MD_ID_PREFIX + target.slice(1))}`) : null;
  if (note) {
    const copy = /** @type {Element} */ (note.cloneNode(true));
    copy.querySelectorAll(`.footnote-backref, ${MD_FIND_SKIP}`).forEach((el) => el.remove());
    const text = (copy.textContent ?? '').replace(/\s+/g, ' ').trim();
    if (text) return mdCut(text, 200);
  }
  // Line breaks and characters that turn the direction of the text could show another address.
  return mdCut(target.replace(/[\s\u0000-\u001f\u200b-\u200f\u202a-\u202e\u2060-\u2069\ufeff]/g, encodeURIComponent), 300);
}

/**
 * `scrollToFragment`: the host found that a clicked link points to this very document (`readme.md#usage`,
 * `self.docx#bookmark`): behave like an in-page `#usage` link.
 * @param {Extract<HostMessage, { type: 'scrollToFragment' }>} msg
 */
function mdOnScrollToFragment(msg) {
  const fragment = encodeURIComponent(typeof msg.fragment === 'string' ? msg.fragment : '');
  if (currentKind() === 'docx') {
    if (docxState.page) mdScrollToFragment(docxState.page, fragment, null, docxState.scroll);
  } else if (mdState.article) {
    const article = mdState.article;
    const go = () => mdGoToLink(article, msg.fragment, fragment, msg.line);
    if (msg.opened || mdState.mode !== 'preview') go();
    else mdJump(go);
  }
}

/**
 * (0.2.2) The heading (or anchor) a link names, else its line (`#L10`); in Edit mode the block of it.
 * @param {HTMLElement} article
 * @param {string} id decoded fragment
 * @param {string} fragment encoded fragment
 * @param {number | undefined} line
 */
function mdGoToLink(article, id, fragment, line) {
  if (mdState.mode === 'wysiwyg') {
    const name = id.replace(/^user-content-/i, '');
    const entry = mdState.toc.find((t) => t.slug === name) ?? mdState.toc.find((t) => t.slug.toLowerCase() === name.toLowerCase());
    const to = entry?.line ?? line ?? mdAnchorLine(name);
    if (to === undefined) {
      mdNoTarget(id);
      return;
    }
    if (mdw.ready) mdwScrollToLine(to);
    else mdx.startLine = to;
    return;
  }
  if (typeof line === 'number') {
    mdFinishDeferredBlocks(); // the line may be in a block not built yet
    if (!mdFindAnchorTarget(article, id, mdState.toc) && mdState.view) {
      mdRestoreScroll(mdState.view, article, { line, offset: 0, top: 0 });
      return;
    }
  }
  mdScrollToFragment(article, fragment, mdState.toc, mdState.scroll);
}

/** Comments, fenced code and inline code of a source: matched before the anchor, so that one inside them is passed over. */
const MD_NOT_HTML = '<!--[\\s\\S]*?(?:-->|$)|(`{3,}|~{3,})[\\s\\S]*?(?:\\1|$)|(``?)(?!`)(?:(?!\\r?\\n[ \\t]*\\r?\\n)[\\s\\S])*?\\2';

/** The source line of an anchor written in HTML (`<a id="x">`): Edit mode shows raw HTML as text. @param {string} name */
function mdAnchorLine(name) {
  if (!name) return undefined;
  const anchor = `<[a-z][^<>]*\\s(?:id|name)\\s*=\\s*["']?${name.replace(/[\\^$.*+?()[\]{}|/]/g, '\\$&')}["'\\s>]`;
  for (const m of mdState.source.matchAll(new RegExp(`${MD_NOT_HTML}|(${anchor})`, 'gi'))) {
    if (m[3]) return mdState.source.slice(0, m.index).split(/\r\n|\r|\n/).length - 1;
  }
  return undefined;
}

/** `#` and `#top` are the top of the page. @param {string} id decoded fragment */
function mdIsTop(id) {
  return !id || id.toLowerCase() === 'top';
}

/** Says that a link of this file, or to it, names nothing in it. @param {string} id decoded fragment */
function mdNoTarget(id) {
  if (!mdIsTop(id)) mdFlash(`This file has no heading or anchor "${mdCut(id, 80)}".`);
}

/** @param {string} text @param {number} max characters kept from the start */
function mdCut(text, max) {
  return text.length > max ? `${text.slice(0, max).replace(/[\ud800-\udbff]$/, '')}...` : text;
}

/** Opens the closed <details> around an element or text (not the one whose summary it is in). @param {Node} node */
function mdOpenDetails(node) {
  for (let el = node.parentElement?.closest('details'); el; el = el.parentElement?.closest('details')) {
    if (!el.open && !el.querySelector(':scope > summary')?.contains(node)) el.open = true;
  }
}

/**
 * @param {HTMLElement} scope
 * @param {string} fragment raw (still URI-encoded) fragment without '#'
 * @param {MdTocEntry[] | null} toc
 * @param {MdScrollKeeper} keeper
 */
function mdScrollToFragment(scope, fragment, toc, keeper) {
  let id = fragment;
  try {
    id = decodeURIComponent(fragment);
  } catch {
    // malformed escape: use the raw text
  }
  let target = id ? mdFindAnchorTarget(scope, id, toc) : null;
  if (!target && id && scope === mdState.article && mdState.deferred) {
    mdFinishDeferredBlocks(); // the target may be in a block not built yet
    target = mdFindAnchorTarget(scope, id, toc);
  }
  if (scope === mdState.article) {
    if (target) mdOpenDetails(target);
    else if (!mdIsTop(id)) {
      mdNoTarget(id);
      return;
    }
  }
  keeper.anchor = null; // an explicit jump replaces any held position
  keeper.top = null;
  const view = scope.closest('.md-view, .docx-view');
  if (!target) {
    if (view instanceof HTMLElement && mdIsTop(id)) {
      view.scrollTop = 0;
      view.focus({ preventScroll: true }); // the next Tab starts at the top, like the browser's own "#top"
    }
    return;
  }
  const marked = mdMarkedElement(target, scope);
  // The anchor's own line when it is inside the marked block (an anchor in the middle of a paragraph), else that block.
  const shown = marked !== target && marked.contains(target) && target.getClientRects().length ? target : marked;
  if (scope === mdState.article && view instanceof HTMLElement) {
    // A row of a long table of a large document is far below the estimated height of its block.
    mdLayOutBlock(mdState.article, shown.closest('.md-article > *'));
    // Not scrollIntoView: in VS Code it also moves the page around the view (the toolbar loses some px at the top).
    mdScrollSideways(shown, view, () => shown.getBoundingClientRect());
    const room = MD_JUMP_ROOM + mdHeadOver(shown);
    view.scrollTop += shown.getBoundingClientRect().top - mdHeadMoved(shown) - view.getBoundingClientRect().top - room;
  } else shown.scrollIntoView({ block: 'start', inline: 'nearest' });
  // Held where it landed while the blocks around it get their real height (a large document's blocks just built).
  if (view instanceof HTMLElement) {
    const held = shown.closest('.md-long-table > thead')?.parentElement ?? shown;
    mdKeepScroll(view, keeper, held, held.getBoundingClientRect().top - view.getBoundingClientRect().top, null);
  }
  mdFlashTarget(marked);
  mdFocusTarget(marked);
}

/** Blocks an empty anchor stands for (see mdMarkedElement). */
const MD_MARKED_BLOCKS = 'h1, h2, h3, h4, h5, h6, p, li, dt, dd, td, th, caption, figcaption, summary, blockquote, pre';

/**
 * The element an in-page jump highlights and focuses. Usually the target itself; an empty named anchor (`<a name>`,
 * `<a id>` of a Word bookmark or TOC entry) has no area to highlight and cannot take focus, so the block it is in stands
 * for it (`<h1><a id="_Toc1"></a>Chapter 2</h1>`), or, when that block shows nothing else (an anchor alone on its line
 * before a heading), the next element that does.
 * @param {Element} target
 * @param {HTMLElement} scope
 * @returns {Element}
 */
function mdMarkedElement(target, scope) {
  /** @param {Element} el */
  const hasArea = (el) => {
    const rect = el.getBoundingClientRect();
    return rect.width > 0 && rect.height > 0;
  };
  if (hasArea(target) || !target.getClientRects().length) return target; // shown, or not rendered at all
  const block = target.parentElement && target.parentElement.closest(MD_MARKED_BLOCKS);
  const start = block && scope.contains(block) ? block : target;
  if (start !== target && hasArea(start)) return start;
  for (let el = /** @type {Element | null} */ (start); el && el !== scope; el = el.parentElement) {
    for (let next = el.nextElementSibling; next; next = next.nextElementSibling) if (hasArea(next)) return next;
  }
  return start;
}

/**
 * Moves keyboard focus to the element an in-page link jumped to, as the browser's own fragment navigation moves the
 * sequential focus starting point: the next Tab continues after the target (e.g. inside the footnote) instead of
 * after the link, and screen readers read the target. A target that is not focusable gets tabindex="-1" while it has
 * focus (class md-focus-target: no focus ring, the flash highlight marks it).
 * @param {Element} el
 */
function mdFocusTarget(el) {
  if (!(el instanceof HTMLElement || el instanceof SVGElement)) return;
  if (el.tabIndex < 0 && !el.hasAttribute('tabindex')) {
    el.setAttribute('tabindex', '-1');
    el.classList.add('md-focus-target');
    el.addEventListener(
      'blur',
      () => {
        el.removeAttribute('tabindex');
        el.classList.remove('md-focus-target');
      },
      { once: true },
    );
  }
  el.focus({ preventScroll: true });
}

/**
 * Finds the element a fragment points to: `id` / `name` (with or without the sanitizer's `user-content-` prefix,
 * exact then lower-case), then the TOC (heading whose id did not survive sanitizing) by its source line.
 * @param {HTMLElement} scope
 * @param {string} id decoded fragment
 * @param {MdTocEntry[] | null} toc
 * @returns {Element | null}
 */
function mdFindAnchorTarget(scope, id, toc) {
  const variants = id === id.toLowerCase() ? [id] : [id, id.toLowerCase()];
  for (const variant of variants) {
    for (const candidate of [MD_ID_PREFIX + variant, variant]) {
      const escaped = CSS.escape(candidate);
      const el = scope.querySelector(`#${escaped}`) || scope.querySelector(`[name="${escaped}"]`);
      if (el) return el;
    }
  }
  if (toc && toc.length) {
    const lower = id.toLowerCase();
    const entry = toc.find((t) => t.slug === id) || toc.find((t) => t.slug.toLowerCase() === lower);
    if (entry) {
      const heading = scope.querySelector(
        ['h1', 'h2', 'h3', 'h4', 'h5', 'h6'].map((h) => `${h}[data-source-line="${entry.line}"]`).join(','),
      );
      if (heading) return heading;
    }
  }
  return null;
}

/**
 * Briefly highlights the element an in-page link jumped to.
 * @param {Element} el
 */
function mdFlashTarget(el) {
  el.classList.remove('md-target-flash');
  void (/** @type {HTMLElement} */ (el).offsetWidth); // restart the animation
  el.classList.add('md-target-flash');
  el.addEventListener('animationend', () => el.classList.remove('md-target-flash'), { once: true });
}

// ----- MARKDOWN: HELPERS -----

/**
 * @param {number} ms
 * @returns {Promise<void>}
 */
function mdDelay(ms) {
  return new Promise((resolve) => window.setTimeout(resolve, ms));
}

/**
 * @param {unknown} err
 * @returns {string}
 */
function mdErrorMessage(err) {
  if (err instanceof Error) return err.message || String(err);
  if (typeof err === 'string') return err;
  if (err && typeof err === 'object' && 'message' in err) return String(/** @type {{ message: unknown }} */ (err).message);
  return String(err);
}

/**
 * @param {Event} event
 */
function mdPreventDefault(event) {
  event.preventDefault();
}

/**
 * Unexpected failure while building a view: log it and show the error page (never a blank panel).
 * @param {unknown} err
 * @param {string} message
 * @param {boolean} canReopenAsText
 */
function mdFail(err, message, canReopenAsText) {
  logError(message, err);
  showError({ message, detail: errorDetail(err), canReopenAsText });
}

// ----- MARKDOWN: FRAME & TOOLBAR -----
// (v0.2.0, P6; contract §9.1) The preview sits in `div.md-app`: a toolbar (TOC toggle, the radiogroup Preview | Edit, the
// button "Text edit", a status text and "Edit anyway") over `div.md-body` = [`nav.md-toc` | `.md-view` | `.md-wysiwyg`]. `.md-view`
// stays the scroller of the preview. The mode is per panel: the host's `defaultMode` is only the start; the toolbar
// choice is kept in the webview state (`markdownMode`) and reported to the host with `setMode` (the host sends blocks, not html, for Edit;
// "Text edit" is no mode: it asks the host to reopen this tab in VS Code's text editor). A mode that cannot be used (kill switch,
// read-only file, too large, wrong encoding) stays focusable with `aria-disabled` and says why.

/** @typedef {'preview' | 'wysiwyg'} MdMode  ('wysiwyg' is the id of the mode users see as "Edit") */
/**
 * @typedef {object} MdFrame
 * @property {HTMLElement} app
 * @property {HTMLElement} body
 * @property {HTMLElement} toc  `nav.md-toc`
 * @property {HTMLButtonElement} tocBtn
 * @property {Record<MdMode, HTMLButtonElement>} radios
 * @property {HTMLElement} status  polite live region of the toolbar
 * @property {HTMLButtonElement} anyway  "Edit anyway" (hidden unless the host offers it)
 * @property {HTMLElement} wysiwyg  `.md-wysiwyg`: the editor's holder (hidden unless the mode is WYSIWYG)
 */
/**
 * @typedef {object} MdAvailability  whether the WYSIWYG editor may be shown, and may be typed in
 * @property {'ok' | 'readonly' | 'disabled'} state  ok: editable; readonly: shown but not editable (save check open); disabled: not offered
 * @property {string} reason
 */

const MD_STATE_MODE_KEY = 'markdownMode';
const MD_MODES = /** @type {MdMode[]} */ (['preview', 'wysiwyg']);
const MD_MODE_LABELS = { preview: 'Preview', wysiwyg: 'Edit' };
const MD_TEXT_EDIT_TITLE = `Text edit: show this file in VS Code's text editor in this tab. To come back: ${/Mac/.test(navigator.platform) ? 'Cmd' : 'Ctrl'}+Shift+V, or Back to Preview / Edit in the status bar.`;
/** A message in the status line (an edit that was refused, a mode that is off) stays this long, then the base text returns. */
const MD_STATUS_MS = 6000;
const MD_FRAME_ICONS = {
  back: '<svg viewBox="0 0 16 16" width="16" height="16"><path d="M13.5 8h-11M7 3.5 2.5 8 7 12.5" fill="none" stroke="currentColor" stroke-width="1.5" stroke-linecap="round" stroke-linejoin="round"/></svg>',
  toc: '<svg viewBox="0 0 16 16" width="16" height="16"><path d="M2.5 4h1M2.5 8h1M2.5 12h1M6 4h7.5M6 8h7.5M6 12h7.5" fill="none" stroke="currentColor" stroke-width="1.5" stroke-linecap="round"/></svg>',
};

/** What the webview knows besides the preview: edit state, limits, line break, blocks (only while the host is in WYSIWYG). */
const mdx = {
  /** @type {EditState | null} */
  editState: null,
  /** @type {{ wysiwyg: boolean, reason?: string, weight?: number } | null} */
  limits: null,
  eol: /** @type {'\n' | '\r\n'} */ ('\n'),
  /** @type {MdSourceBlock[] | null} */
  blocks: null,
  resourceBase: '',
  /** (0.2.2) @type {MdPreviewSettings} */
  preview: {},
  /** A message for the status line and when it goes away. */
  flash: '',
  flashQuiet: false,
  flashTimer: 0,
  /** (0.2.2) The way back from Text edit into Edit mode: the editor scrolls to this source line once it is ready. @type {number | null} */
  startLine: /** @type {number | null} */ (null),
  /** (0.2.2) Edit -> Preview: the preview scrolls to this source line when its rendering arrives. @type {number | null} */
  previewLine: /** @type {number | null} */ (null),
  /** (0.2.2) This page was loaded again after the Edit mode editor did not load. */
  reloaded: false,
  /** (0.2.2) The host was asked to load the page again. */
  reloading: false,
};

/** @type {MdFrame | null} */
let mdFrame = null;

/**
 * The fields of an init / markdownUpdate that belong to editing (read by mdAcceptMessage).
 * @param {MdMessage} msg
 */
function mdAcceptEditing(msg) {
  if (msg.editState && typeof msg.editState === 'object') mdx.editState = msg.editState;
  if (msg.limits && typeof msg.limits === 'object') mdx.limits = msg.limits;
  if (msg.eol === '\n' || msg.eol === '\r\n') mdx.eol = msg.eol;
  mdx.blocks = Array.isArray(msg.blocks) ? msg.blocks : null;
  if (typeof msg.resourceBase === 'string') mdx.resourceBase = msg.resourceBase;
}

/** The mode this panel starts in: the toolbar choice of an earlier view of this webview, else the host's default. */
function mdStartMode(/** @type {string | undefined} */ hostMode) {
  const stored = /** @type {unknown} */ (getStateKey(MD_STATE_MODE_KEY));
  const wanted = MD_MODES.find((m) => m === stored) ?? MD_MODES.find((m) => m === hostMode) ?? 'preview';
  return wanted === 'wysiwyg' && mdWysiwygAvailability().state === 'disabled' ? /** @type {MdMode} */ ('preview') : wanted;
}

/** (0.2.2) The source line at the top of the panel, for Text edit (the Preview stays on screen while Edit loads). */
function mdTopLine() {
  return Math.floor(mdState.mode === 'wysiwyg' && mdw.ready ? mdwLineAtTop() : mdLineAtTop());
}

/**
 * Whether WYSIWYG can be used now, from the host's edit state and size limits (contract §9.5).
 * @returns {MdAvailability}
 */
function mdWysiwygAvailability() {
  const limits = mdx.limits;
  if (limits && !limits.wysiwyg) return { state: 'disabled', reason: limits.reason || 'This file is too large for Edit mode. Use Text edit to change the Markdown source.' };
  const es = mdx.editState;
  if (!es) return { state: 'disabled', reason: 'Edit mode is not available in this version.' };
  if (!es.editable) return { state: 'disabled', reason: es.reason || 'Editing is not available for this file.' };
  if (Array.isArray(es.kinds) && es.kinds.includes('mdText')) return { state: 'ok', reason: '' };
  if (es.code === 'fidelity') return { state: 'readonly', reason: es.reason || 'Saving in VS Code would change parts of this file you did not edit.' };
  return { state: 'disabled', reason: es.reason || 'Edit mode is not available for this file.' };
}

/**
 * The toolbar and the body around the preview. Called by showMarkdown with the finished `.md-view`.
 * @param {HTMLElement} view
 * @returns {HTMLElement} `.md-app`
 */
function mdBuildFrame(view) {
  /** @type {Record<string, HTMLButtonElement>} */
  const radios = {};
  const group = h('div', { class: 'md-modes fv-group fv-seg', role: 'radiogroup', 'aria-label': 'Markdown view' });
  for (const mode of MD_MODES) {
    const button = /** @type {HTMLButtonElement} */ (
      h('button', { class: 'md-mode-btn fv-seg-btn', type: 'button', role: 'radio', 'aria-checked': 'false', tabindex: '-1', dataset: { mode, label: MD_MODE_LABELS[mode] }, onclick: () => mdChooseMode(mode) }, MD_MODE_LABELS[mode])
    );
    radios[mode] = button;
    group.append(button);
  }
  group.addEventListener('keydown', mdOnModeKeyDown);
  // "Text edit" is an action, not a mode: a plain button with its own look, no radio state and no data-mode.
  const textBtn = h('button', { class: 'md-text-btn fv-btn fv-btn-secondary', type: 'button', title: MD_TEXT_EDIT_TITLE, onclick: () => post({ type: 'setMode', mode: 'text', line: mdTopLine() }) }, 'Text edit');
  const tocBtn = /** @type {HTMLButtonElement} */ (
    h('button', { class: 'fv-icon-btn md-toc-btn', type: 'button', title: 'Table of contents', 'aria-label': 'Table of contents', 'aria-pressed': 'false', 'aria-controls': 'md-toc', onclick: () => mdTocToggle() }, icon(MD_FRAME_ICONS.toc))
  );
  const status = h('span', { class: 'md-status', role: 'status', 'aria-live': 'polite' });
  const anyway = /** @type {HTMLButtonElement} */ (
    h('button', { class: 'md-anyway fv-btn fv-btn-secondary', type: 'button', hidden: true, onclick: () => post({ type: 'editAnyway' }) }, 'Edit anyway…')
  );
  const toolbar = h('div', { class: 'md-toolbar fv-bar', role: 'toolbar', 'aria-label': 'Markdown toolbar' }, tocBtn, group, textBtn, status, anyway, mdBuildViewTools());
  const toc = h('nav', { class: 'md-toc', id: 'md-toc', 'aria-label': 'Table of contents', hidden: true });
  const wysiwyg = h('div', { class: 'md-wysiwyg', hidden: true });
  const body = h('div', { class: 'md-body' }, toc, view, wysiwyg, mdBuildFind());
  const app = h('div', { class: 'md-app', dataset: { mode: mdState.mode } }, toolbar, body);
  mdFrame = { app, body, toc, tocBtn, radios: /** @type {Record<MdMode, HTMLButtonElement>} */ (radios), status, anyway, wysiwyg };
  return app;
}

/** After the first init: the table of contents, the toolbar state and the mode the host has to know about. */
function mdFrameStart(/** @type {MdMessage} */ msg) {
  mdTocInit();
  mdPosInit();
  mdFrameRefresh();
  // The host starts in its default mode: tell it the mode this panel is really in.
  if (mdState.mode !== msg.mode) post({ type: 'setMode', mode: mdState.mode });
  if (mdState.mode === 'wysiwyg') mdwEnter();
  // (0.2.2) Back from Text edit, but Edit is off now: say why the panel shows the Preview.
  else if (msg.returnMode === 'wysiwyg') {
    const availability = mdWysiwygAvailability();
    if (availability.state === 'disabled') mdFlash(`Edit is not available: ${availability.reason}`);
  }
}

/** Radio states, status text, "Edit anyway", the table of contents and the task checkboxes follow the latest state. */
function mdFrameRefresh() {
  const frame = mdFrame;
  if (!frame) return;
  const availability = mdWysiwygAvailability();
  for (const mode of MD_MODES) {
    const button = frame.radios[mode];
    const checked = mode === mdState.mode;
    button.setAttribute('aria-checked', String(checked));
    button.tabIndex = checked ? 0 : -1;
    const off = mode === 'wysiwyg' && availability.state === 'disabled';
    if (off) button.setAttribute('aria-disabled', 'true');
    else button.removeAttribute('aria-disabled');
    button.title = off ? `Edit is not available: ${availability.reason}` : mode === 'wysiwyg' ? 'Edit: change the formatted document' : 'Read-only rendering';
  }
  // (a panel whose mode is off falls back to the preview: its radio would otherwise stay unreachable)
  if (!MD_MODES.some((mode) => mode === mdState.mode)) frame.radios.preview.tabIndex = 0;
  frame.app.dataset.mode = mdState.mode;
  const es = mdx.editState;
  const offer = es && es.code === 'fidelity' && es.canEditAnyway && mdState.mode === 'wysiwyg' ? es.canEditAnyway : null;
  frame.anyway.hidden = !offer;
  frame.anyway.title = offer ? offer.details.join('\n') : '';
  mdShowStatus();
}

/** The status line: a fresh message first, else what the current mode needs to say. */
function mdShowStatus() {
  const frame = mdFrame;
  if (!frame) return;
  let text = mdx.flash;
  if (!text && mdState.mode === 'wysiwyg') {
    const availability = mdWysiwygAvailability();
    if (availability.state === 'readonly') text = mdReadonlyText(availability.reason);
    else if (mdw.failure) text = mdw.failure;
    else if (!mdw.ready) text = mdw.progress || 'Loading Edit mode…';
  }
  if (frame.status.textContent !== text) frame.status.textContent = text;
  // A message that has no room in the toolbar (a narrow panel) is shown at the bottom, over the page.
  frame.status.classList.remove('md-status-over');
  frame.status.classList.toggle('md-status-over', mdx.flash !== '' && !mdx.flashQuiet && frame.status.scrollWidth > frame.status.clientWidth);
}

/** The title the host gave for a read-only WYSIWYG (the reason is long; the details are in the button's tooltip). */
function mdReadonlyText(/** @type {string} */ reason) {
  const offer = mdx.editState && mdx.editState.canEditAnyway;
  return offer ? `Read-only: ${offer.title}` : reason;
}

/**
 * A message in the status line for a few seconds (live region: read by screen readers).
 * @param {string} text
 * @param {boolean} [quiet] what it says can be seen: without room in the toolbar it is only read out
 */
function mdFlash(text, quiet = false) {
  const again = text !== '' && mdFrame?.status.textContent === text;
  mdx.flash = text;
  mdx.flashQuiet = quiet;
  window.clearTimeout(mdx.flashTimer);
  mdx.flashTimer = window.setTimeout(() => {
    mdx.flash = '';
    mdShowStatus();
  }, MD_STATUS_MS);
  if (again && mdFrame) {
    mdFrame.status.textContent = ''; // empty for a moment: the same message is read again
    window.setTimeout(mdShowStatus, 50);
  } else mdShowStatus();
}

/** Toolbar choice (click, Enter, Space or arrow key on a radio). @param {MdMode} mode */
function mdChooseMode(mode) {
  if (mode === 'wysiwyg') {
    const availability = mdWysiwygAvailability();
    if (availability.state === 'disabled') {
      mdFlash(availability.reason);
      return;
    }
  }
  if (mode === mdState.mode) return;
  setStateKey(MD_STATE_MODE_KEY, mode);
  void mdSwitchMode(mode);
}

let mdSwitching = Promise.resolve();

/**
 * Switches the panel to `mode`: pending WYSIWYG typing is sent first; the host answers `setMode` with a rendering that
 * fits the mode (html for Preview, blocks for WYSIWYG).
 * @param {MdMode} mode
 */
function mdSwitchMode(mode) {
  mdSwitching = mdSwitching.then(async () => {
    const previous = mdState.mode;
    if (previous === mode || !mdFrame) return;
    // (0.2.2) The new mode starts at the source line at the top of the old one (until Edit is ready, Preview is shown).
    const line = Math.floor(previous === 'wysiwyg' && mdw.ready ? mdwLineAtTop() : mdLineAtTop());
    mdx.startLine = mode === 'wysiwyg' ? line : null;
    mdx.previewLine = mode === 'wysiwyg' ? null : line;
    if (previous === 'wysiwyg') await mdwLeave();
    mdFindClose();
    mdState.mode = mode;
    if (mdState.view) mdState.view.dataset.mode = mode;
    post({ type: 'setMode', mode });
    mdFrameRefresh();
    if (mode === 'wysiwyg') mdwEnter();
    else {
      mdwShow(false);
      mdPreviewToStartLine();
      mdTocCurrentSoon();
    }
  });
  return mdSwitching.catch((err) => logError('Could not switch the Markdown mode', err));
}

/** (0.2.2) After Edit -> Preview: the preview scrolls to the line Edit showed, once it has a rendering (Edit sends none). */
function mdPreviewToStartLine() {
  const line = mdx.previewLine;
  if (line === null || mdState.mode !== 'preview' || !mdState.view || !mdState.article || !mdState.html) return;
  mdx.previewLine = null;
  mdRestoreScroll(mdState.view, mdState.article, { line, offset: 0, top: 0 });
}

/**
 * The panel could not stay in its mode (WYSIWYG load failed, self-check, the host says it is off): back to Preview.
 * @param {string} reason shown in the status line
 */
function mdFallbackToPreview(reason) {
  log('info', `Markdown: back to Preview (${reason})`);
  if (mdState.mode === 'wysiwyg') {
    mdState.mode = 'preview';
    if (mdState.view) mdState.view.dataset.mode = 'preview';
    mdwShow(false);
    post({ type: 'setMode', mode: 'preview' });
  }
  mdFrameRefresh();
  mdFlash(reason);
}

/** Radio keys: Left / Up and Right / Down move (and choose, unless the mode is off), Home / End jump. @param {KeyboardEvent} e */
function mdOnModeKeyDown(e) {
  if (e.altKey || e.ctrlKey || e.metaKey || e.shiftKey || e.isComposing || !mdFrame) return;
  const current = MD_MODES.find((mode) => mdFrame && mdFrame.radios[mode] === e.target);
  if (!current) return;
  let index = MD_MODES.indexOf(current);
  switch (e.key) {
    case 'ArrowLeft':
    case 'ArrowUp':
      index = (index + MD_MODES.length - 1) % MD_MODES.length;
      break;
    case 'ArrowRight':
    case 'ArrowDown':
      index = (index + 1) % MD_MODES.length;
      break;
    case 'Home':
      index = 0;
      break;
    case 'End':
      index = MD_MODES.length - 1;
      break;
    case ' ':
    case 'Enter':
      e.preventDefault();
      mdChooseMode(current);
      return;
    default:
      return;
  }
  e.preventDefault();
  const next = MD_MODES[index];
  const button = mdFrame.radios[next];
  // Roving tabindex: the focused radio is the one Tab returns to; an unusable one is focused but not chosen.
  for (const mode of MD_MODES) mdFrame.radios[mode].tabIndex = mode === next ? 0 : -1;
  button.focus();
  mdChooseMode(next);
}

/**
 * `editState` message: the document became (or stopped being) editable, the save check finished, "Edit anyway" was accepted.
 * @param {EditStateMessage} msg
 */
function mdOnEditState(msg) {
  if (currentKind() !== 'markdown' || !mdFrame || !msg.state || typeof msg.state !== 'object') return;
  mdx.editState = msg.state;
  // The task checkboxes follow the state (an update without html carries nothing else, see MarkdownView.setEditState).
  const editable = msg.state.editable !== false;
  mdState.readOnly = !editable;
  mdState.readOnlyReason = !editable && typeof msg.state.reason === 'string' ? msg.state.reason : '';
  if (mdState.article) mdTasksAfterRender(mdState.article);
  mdFrameRefresh();
  mdwOnEditStateChange();
}

/**
 * `markdownUpdate` hook (called after mdAcceptMessage): updates that belong to the WYSIWYG editor, or that tell a WYSIWYG
 * panel the host fell back to Preview, are handled here. Returns true when the preview must not be patched.
 * @param {MdMessage} msg
 * @returns {boolean}
 */
function mdFrameOnUpdate(msg) {
  mdFrameRefresh();
  mdTocRebuild();
  const fromWysiwygHost = Array.isArray(msg.blocks);
  if (mdState.mode === 'wysiwyg') {
    if (fromWysiwygHost) {
      mdwOnUpdate(msg);
      return true;
    }
    if (mdWysiwygAvailability().state !== 'disabled') return true; // a Preview update sent before the host got `setMode`
    mdFallbackToPreview(mdWysiwygAvailability().reason);
    return false;
  }
  if (fromWysiwygHost) return true; // a WYSIWYG update that crossed our switch back to Preview: the host will send the html
  mdPosOnUpdate();
  return false;
}

/** `.md-view` and `.md-wysiwyg` swap: only one of them is shown. @param {boolean} on */
function mdwShow(on) {
  const frame = mdFrame;
  if (!frame) return;
  frame.wysiwyg.hidden = !on;
  if (mdState.view) mdState.view.hidden = on;
}

/** Disposal of the frame (new init, error page). */
function mdFrameDispose() {
  window.clearTimeout(mdx.flashTimer);
  mdx.flash = '';
  mdFrame = null;
  mdJumps.back = [];
  mdJumps.forward = [];
  mdFindReset();
  mdTocDispose();
  mdPosDispose();
  mdwDispose();
}

// ----- MARKDOWN: PREVIEW KEYS & TOOLS (0.2.2) -----
// Back, find, zoom and double-click of the Preview (0.2.2). None of them changes the document or exists in Edit mode, which
// keeps its keys.

/** The Back, find and zoom buttons at the end of the toolbar (viewer.css hides them in Edit mode). @returns {HTMLElement} */
function mdBuildViewTools() {
  const button = (/** @type {string} */ title, /** @type {string} */ label, /** @type {Node | string} */ content, /** @type {string} */ cls, /** @type {() => void} */ run) =>
    /** @type {HTMLButtonElement} */ (h('button', { class: `fv-icon-btn ${cls}`, type: 'button', title, 'aria-label': label, onclick: run }, content));
  mdFind.btn = button('Find (Ctrl+F)', 'Find', icon(PDF_ICONS.search), 'md-find-btn', () => (mdFind.bar?.hidden === false ? mdFindClose() : mdFindOpen()));
  mdFind.btn.setAttribute('aria-expanded', 'false');
  const altLeft = /Mac/.test(navigator.platform) ? 'Option+Left' : 'Alt+Left';
  mdJumps.btn = button(`Back to where you were (${altLeft})`, 'Back', icon(MD_FRAME_ICONS.back), 'md-back-btn', () => mdJumpBack(-1));
  mdJumps.btn.hidden = true;
  mdZoom.label = h('button', { class: 'fv-zoom-label', type: 'button', title: 'Reset zoom (Ctrl+0)', onclick: () => mdZoomSet(1) });
  return h(
    'div',
    { class: 'md-view-tools' },
    mdJumps.btn,
    mdFind.btn,
    h(
      'div',
      { class: 'md-zoom fv-group', role: 'group', 'aria-label': 'Zoom' },
      button('Zoom out (Ctrl+-)', 'Zoom out', icon(ICONS.minus), 'fv-zoom-btn', () => mdZoomStep(-1)),
      mdZoom.label,
      button('Zoom in (Ctrl+=)', 'Zoom in', icon(ICONS.plus), 'fv-zoom-btn', () => mdZoomStep(1)),
    ),
  );
}

/**
 * Keys of the Preview, the same as in the PDF view: Ctrl+F find, F3 / Ctrl+G (with Shift: previous) next match, Escape
 * closes the find bar, Ctrl+= / Ctrl+- / Ctrl+0 zoom (the diagram, when one is in full screen). On `window`, before
 * VS Code's own key handling of the page.
 * @param {KeyboardEvent} e
 */
function mdPreviewOnKeyDown(e) {
  if (mdState.mode !== 'preview' || e.isComposing || e.altKey || !mdFrame) return;
  const stage = mdDiagramFull && mdDiagramHostOf(mdDiagramFull.overlay);
  const ctrl = e.ctrlKey || e.metaKey;
  const key = e.key;
  const open = mdFind.bar?.hidden === false;
  /** @type {(() => void) | null} */
  let action = null;
  if (ctrl) {
    if (key === '+' || key === '=' || e.code === 'NumpadAdd') action = () => (stage ? mdDiagramZoom(stage, MD_DIAGRAM_ZOOM_STEP) : mdZoomStep(1));
    else if (key === '-' || key === '_' || e.code === 'NumpadSubtract') action = () => (stage ? mdDiagramZoom(stage, 1 / MD_DIAGRAM_ZOOM_STEP) : mdZoomStep(-1));
    else if (key === '0' || e.code === 'Numpad0') action = () => (stage ? mdDiagramFit(stage) : mdZoomSet(1));
    else if (stage) return;
    else if (!e.shiftKey && (key === 'f' || key === 'F')) action = mdFindOpen;
    else if ((key === 'g' || key === 'G') && open) action = () => mdFindStep(e.shiftKey ? -1 : 1);
  } else if (stage) return;
  else if (key === 'F3') action = open ? () => mdFindStep(e.shiftKey ? -1 : 1) : mdFindOpen;
  else if (key === 'Escape' && open && !(e.target instanceof Element && e.target.closest('.md-toc-row, .fv-menu'))) action = mdFindClose; // these close themselves
  if (!action) return;
  e.preventDefault();
  e.stopPropagation();
  action();
}

// ----- back after a jump -----
// The reading places before the last jumps inside the file (a link, a footnote, an entry of the contents). In memory only.

const MD_JUMPS_MAX = 20;
/** @typedef {ReturnType<typeof mdReadingPlace> & { focus?: Element | null }} MdPlace `focus`: what had the focus, e.g. the link */
const mdJumps = {
  /** @type {MdPlace[]} */
  back: [],
  /** @type {MdPlace[]} */
  forward: [],
  /** @type {HTMLElement | null} */
  btn: null,
  /** The arrow key that is down was ours. */
  taken: false,
};

/** Runs a jump inside the Preview and keeps the place before it, if the page moved. @param {() => void} go */
function mdJump(go) {
  const { view, article } = mdState;
  if (!view || !article) return;
  const place = { ...mdReadingPlace(view, article), focus: document.activeElement };
  const top = view.scrollTop;
  go();
  if (Math.abs(view.scrollTop - top) < 1) return;
  if (mdx.flash) mdFlash(''); // of an action before
  mdJumps.back = [...mdJumps.back, place].slice(-MD_JUMPS_MAX);
  mdJumps.forward = [];
  mdJumpsShow();
}

function mdJumpsShow() {
  const { btn } = mdJumps;
  if (!btn) return;
  if (!mdJumps.back.length && document.activeElement === btn) mdState.view?.focus({ preventScroll: true });
  btn.hidden = !mdJumps.back.length;
}

/** The source changed: the places below the change move with their lines. @param {string} before @param {string} after */
function mdJumpsMove(before, after) {
  const places = [...mdJumps.back, ...mdJumps.forward];
  if (!places.length || before === after) return;
  const max = Math.min(before.length, after.length);
  let start = 0;
  while (start < max && before.charCodeAt(start) === after.charCodeAt(start)) start++;
  let same = 0;
  while (same < max - start && before.charCodeAt(before.length - 1 - same) === after.charCodeAt(after.length - 1 - same)) same++;
  const end = mdwLineOfOffset(before, before.length - same);
  const by = mdwLineOfOffset(after, after.length - same) - end;
  for (const place of places) if (place.line !== null && place.line >= end) place.line += by;
}

/** Leaves out the last places that are the present one: the reader scrolled there by hand. @param {MdPlace[]} list */
function mdJumpsPrune(list) {
  const { view, article } = mdState;
  if (!view || !article || !list.length) return;
  const now = mdReadingPlace(view, article);
  for (let last = list.at(-1); last && last.block && last.block === now.block && Math.abs(last.offset - now.offset) <= 1; last = list.at(-1)) list.pop();
  mdJumpsShow();
}

/** Back (-1) to the place before the last jump, or forward (1) again. @param {1 | -1} dir */
function mdJumpBack(dir) {
  const { view, article } = mdState;
  const [from, to] = dir < 0 ? [mdJumps.back, mdJumps.forward] : [mdJumps.forward, mdJumps.back];
  const last = from.at(-1);
  if (!view || !article || !last) return;
  mdJumpsPrune(from);
  const place = from.pop() ?? last;
  to.push({ ...mdReadingPlace(view, article), focus: document.activeElement });
  if (place.block && article.contains(place.block)) {
    mdLayOutBlock(article, place.block);
    mdKeepScroll(view, mdState.scroll, place.block, place.offset, null);
  } else {
    mdFinishDeferredBlocks(); // the block was drawn again or is gone: the one with its line
    mdKeepScroll(view, mdState.scroll, null, 0, place.top);
    mdRestoreScroll(view, article, place);
  }
  mdFocusPlace(view, article, place.focus ?? null); // before the button goes
  mdJumpsShow();
  mdFlash(dir < 0 ? 'Went back.' : 'Went forward.', true);
}

/**
 * The focus on what had it at this place (a link) if it is in view, else on the first element that starts in the view: the
 * next Tab goes on from there. On the view itself it would go to the first link of the file.
 * @param {HTMLElement} view
 * @param {HTMLElement} article
 * @param {Element | null} link
 */
function mdFocusPlace(view, article, link) {
  const box = view.getBoundingClientRect();
  const starts = (/** @type {Element} */ el) => {
    const rect = el.getBoundingClientRect();
    const from = rect.top - mdHeadMoved(el) - mdHeadOver(el);
    return rect.height > 0 && from >= box.top - 1 && rect.top < box.bottom;
  };
  let target = link && article.contains(link) && starts(link) ? link : mdReadingPlace(view, article).block;
  // A long block that starts above the view (a list, a table): the part of it that is in view.
  if (target && !starts(target)) target = Array.from(target.querySelectorAll('*')).find((el) => el instanceof HTMLElement && starts(el)) ?? target;
  if (target) mdFocusTarget(target);
  if (!target || document.activeElement !== target) view.focus({ preventScroll: true });
}

/**
 * Alt+Left / Alt+Right, only when there is a place to go to: else the key is VS Code's (Go Back between editors). One press is one
 * step: the repeats of a press that was ours do not go to VS Code.
 * @param {KeyboardEvent} e
 */
function mdJumpOnKeyDown(e) {
  if (!e.altKey || e.ctrlKey || e.metaKey || e.shiftKey || e.isComposing || mdState.mode !== 'preview' || !mdFrame || mdDiagramFull) return;
  const dir = e.key === 'ArrowLeft' ? -1 : e.key === 'ArrowRight' ? 1 : 0;
  if (!dir) return;
  if (!e.repeat) {
    const list = dir < 0 ? mdJumps.back : mdJumps.forward;
    mdJumps.taken = !(e.target instanceof Element && e.target.matches('input:not([type="checkbox"]), textarea, select'));
    if (mdJumps.taken) mdJumpsPrune(list);
    if (!list.length) mdJumps.taken = false;
  }
  if (!mdJumps.taken) return;
  e.preventDefault();
  e.stopPropagation();
  if (!e.repeat) mdJumpBack(dir);
}

// ----- zoom -----
// The CSS zoom of the article: text, pictures and spaces grow together and the text wraps to the panel. Rects are then in
// screen px but clientWidth and transforms in px of the zoomed box: mdCssZoom converts (used by the diagram tools).

const MD_STATE_ZOOM_KEY = 'markdownZoom';
const MD_ZOOM_STEPS = [0.5, 0.67, 0.75, 0.8, 0.9, 1, 1.1, 1.25, 1.5, 1.75, 2, 2.5, 3];
const mdZoom = {
  value: 1,
  /** Zoom asked for by Ctrl+wheel, applied once per frame. */
  wheel: 0,
  /** The wheel listener of the view may stop the scroll (see mdZoomGuard). */
  guard: false,
  /** @type {HTMLElement | null} */
  label: null,
};

/** @param {Element} el */
function mdCssZoom(el) {
  return /** @type {{ currentCSSZoom?: number }} */ (/** @type {unknown} */ (el)).currentCSSZoom || 1;
}

/** Init: the zoom this webview had before (a reload). Before the scroll position is restored. */
function mdZoomInit() {
  const saved = Number(getStateKey(MD_STATE_ZOOM_KEY));
  mdZoom.value = saved ? clamp(saved, MD_ZOOM_STEPS[0], MD_ZOOM_STEPS[MD_ZOOM_STEPS.length - 1]) : 1;
  mdZoom.wheel = 0;
  mdZoomShow();
  mdZoom.guard = true;
  mdZoomGuard(false);
  const follow = (/** @type {KeyboardEvent} */ e) => mdZoomGuard(e.ctrlKey);
  listen(window, 'keydown', follow, true);
  listen(window, 'keyup', follow, true);
  listen(window, 'blur', () => mdZoomGuard(false));
}

/**
 * A wheel with Ctrl would scroll the page too. A listener that can stop it makes every scroll wait for this script, so
 * the view has one only while Ctrl is held. @param {boolean} on
 */
function mdZoomGuard(on) {
  const view = mdState.view;
  if (!view || on === mdZoom.guard) return;
  mdZoom.guard = on;
  view.removeEventListener('wheel', mdZoomOnWheel);
  view.addEventListener('wheel', mdZoomOnWheel, { passive: !on });
}

function mdZoomShow() {
  if (mdState.article) {
    mdState.article.style.zoom = mdZoom.value === 1 ? '' : String(mdZoom.value);
    mdState.article.style.setProperty('--md-zoom', String(mdZoom.value)); // for lengths that do not grow with the page
  }
  if (!mdZoom.label) return;
  const percent = `${Math.round(mdZoom.value * 100)}%`;
  mdZoom.label.textContent = percent;
  mdZoom.label.setAttribute('aria-label', `Zoom ${percent}, reset`);
}

/** Sets the zoom; the text at the top of the view stays there. @param {number} value */
function mdZoomSet(value) {
  const { view, article } = mdState;
  const next = clamp(value, MD_ZOOM_STEPS[0], MD_ZOOM_STEPS[MD_ZOOM_STEPS.length - 1]);
  if (!view || !article || next === mdZoom.value) return;
  const place = mdTakePlace(view, article);
  mdZoom.value = next;
  mdZoomShow();
  mdPutPlace(view, article, place);
  if (mdState.status) mdState.status.textContent = `Zoom ${Math.round(next * 100)}%`;
  setStateKey(MD_STATE_ZOOM_KEY, next);
}

/** The next zoom step above or below. @param {1 | -1} dir */
function mdZoomStep(dir) {
  const next = dir > 0 ? MD_ZOOM_STEPS.find((z) => z > mdZoom.value * 1.001) : [...MD_ZOOM_STEPS].reverse().find((z) => z < mdZoom.value * 0.999);
  if (next) mdZoomSet(next);
}

/**
 * Ctrl+wheel (also a pinch) zooms the page; over a diagram it zooms the diagram (mdDiagramOnWheel).
 * @param {WheelEvent} e
 */
function mdZoomOnWheel(e) {
  const overDiagram = e.defaultPrevented;
  if (mdZoom.guard && e.ctrlKey) e.preventDefault();
  else mdZoomGuard(e.ctrlKey); // Ctrl was pressed outside of this page
  if (!e.ctrlKey || overDiagram || e.deltaY === 0) return;
  if (!mdZoom.wheel) {
    mdZoom.wheel = mdZoom.value;
    requestAnimationFrame(() => {
      const next = mdZoom.wheel;
      mdZoom.wheel = 0;
      if (next) mdZoomSet(next);
    });
  }
  const lines = e.deltaMode === WheelEvent.DOM_DELTA_PIXEL ? 1 : 33;
  mdZoom.wheel *= Math.exp(-clamp(e.deltaY * lines, -100, 100) * 0.001);
}

// ----- find -----
// VS Code's own find widget for webviews (enableFindWidget) shows no number of matches and would also take Ctrl+F in Edit
// mode, so the Preview has the find bar of the PDF view. The matches are painted with the CSS Custom Highlight API: the
// page itself is not changed, so updates, copy and the scroll position do not notice it.

/** At most this many matches are looked up ("1 of 20000+"). */
const MD_FIND_MAX = 20_000;
const MD_FIND_DEBOUNCE_MS = 150;
/** Not shown as text of the document: controls, the box of a missing image, the hidden MathML copy of a formula, a diagram not drawn yet. */
const MD_FIND_SKIP = 'style, script, [hidden], .md-img-missing, .katex-mathml, .md-copy-button, .md-diagram-tools, .md-mermaid-pending';
/** Elements inside a line of text; any other element ends it (a match never goes over two blocks). */
const MD_FIND_INLINE = new Set('a abbr b bdi bdo cite code data del dfn em font i ins kbd label mark q s samp small span strong sub sup time tt tspan u var wbr'.split(' '));

/** @typedef {ReturnType<Document['createRange']>} DomRange  (`Range` is the cell range of the grid in this file) */

const mdFind = {
  /** @type {HTMLElement | null} */
  bar: null,
  /** @type {HTMLElement | null} */
  btn: null,
  /** @type {HTMLInputElement | null} */
  input: null,
  /** @type {HTMLElement | null} */
  count: null,
  /** The text of the article and the text nodes it was made from; null = read it again (the article changed). */
  index: /** @type {{ text: string, nodes: Text[], starts: number[] } | null} */ (null),
  /** Start and end of every match in the text. @type {[number, number][]} */
  matches: [],
  current: -1,
  /** Where the current match starts, in the search it was shown by: it stays the current one when the article changes. */
  at: /** @type {{ node: Text, offset: number, current: number, matches: [number, number][], nodes: Text[], starts: number[] } | null} */ (null),
  /** The search that waits for the end of the typing. @type {{ flush: () => void } | null} */
  typed: null,
  /** @type {MutationObserver | null} */
  observer: null,
};

/** The bar (hidden) over the preview. @returns {HTMLElement} */
function mdBuildFind() {
  const button = (/** @type {string} */ title, /** @type {string} */ label, /** @type {string} */ svg, /** @type {() => void} */ run) =>
    h('button', { class: 'fv-icon-btn', type: 'button', title, 'aria-label': label, onclick: run }, icon(svg));
  const input = /** @type {HTMLInputElement} */ (
    h('input', { class: 'pdf-find-input fv-field', type: 'text', placeholder: 'Find', autocomplete: 'off', spellcheck: 'false', 'aria-label': 'Find in document' })
  );
  const typed = debounce(() => mdFindSearch(true), MD_FIND_DEBOUNCE_MS);
  mdFind.typed = typed;
  input.addEventListener('input', () => typed());
  input.addEventListener('keydown', (e) => {
    if (e.key !== 'Enter' || e.isComposing || e.ctrlKey || e.altKey || e.metaKey) return;
    e.preventDefault();
    mdFindStep(e.shiftKey ? -1 : 1);
  });
  mdFind.input = input;
  mdFind.count = h('span', { class: 'pdf-find-status', role: 'status', 'aria-live': 'polite' });
  mdFind.bar = h(
    'div',
    { class: 'pdf-findbar md-find fv-float', role: 'search', hidden: true },
    input,
    mdFind.count,
    button('Previous match (Shift+Enter)', 'Previous match', ICONS.chevronUp, () => mdFindStep(-1)),
    button('Next match (Enter)', 'Next match', ICONS.chevronDown, () => mdFindStep(1)),
    button('Close (Escape)', 'Close', ICONS.close, mdFindClose),
  );
  // Typing in the field is undone by the browser, not by the document: the keys do not reach VS Code (D-026). Ctrl+A too: VS Code's
  // Select All came a moment later, and the next letter replaced the first ones.
  mdFind.bar.addEventListener('keydown', (e) => {
    if ((e.ctrlKey || e.metaKey) && !e.altKey && /^[zya]$/i.test(e.key)) e.stopPropagation();
  });
  return mdFind.bar;
}

function mdFindOpen() {
  const { bar, input } = mdFind;
  if (!bar || !input || !mdState.article) return;
  if (bar.hidden) {
    bar.hidden = false;
    mdState.view?.classList.add('md-find-open');
    mdFind.btn?.setAttribute('aria-expanded', 'true');
    // Updates, diagrams drawn later and theme changes: search again, stay on the match.
    const again = debounce(() => mdFindSearch(false), MD_FIND_DEBOUNCE_MS);
    mdFind.observer = new MutationObserver((records) => {
      if (records.every(({ target }) => target instanceof Element && target.matches('.md-code-tools'))) return; // a button, no text
      mdFind.index = null;
      again();
    });
    mdFind.observer.observe(mdState.article, { childList: true, characterData: true, subtree: true });
    mdFindSearch(true);
  }
  input.focus();
  input.select();
}

function mdFindClose() {
  const { bar } = mdFind;
  if (!bar || bar.hidden) return;
  mdFind.typed?.flush();
  const focused = bar.contains(document.activeElement);
  const match = mdFind.current >= 0 ? mdFind.at?.node.parentElement : null;
  bar.hidden = true;
  mdState.view?.classList.remove('md-find-open');
  mdFind.btn?.setAttribute('aria-expanded', 'false');
  mdFindReset();
  if (!focused) return;
  // On the text of the match (or the link it is in), so Tab goes on from there and not from the top of the file.
  const target = match?.closest('a, summary') ?? match;
  if (target) mdFocusTarget(target);
  if (!target || document.activeElement !== target) mdState.view?.focus({ preventScroll: true });
}

/** Stops watching the article and forgets the matches (closed, or the view is disposed). */
function mdFindReset() {
  mdFind.observer?.disconnect();
  mdFind.observer = null;
  mdFind.index = null;
  mdFind.matches = [];
  mdFind.current = -1;
  mdFind.at = null;
  mdFindPaint();
}

/** The text of the article: blocks are separated by a line break, a line break inside a paragraph is a space. */
function mdFindIndex() {
  if (mdFind.index) return mdFind.index;
  mdFinishDeferredBlocks(); // a large document still being built
  /** @type {string[]} */
  const parts = [];
  /** @type {Text[]} */
  const nodes = [];
  /** @type {number[]} */
  const starts = [];
  let length = 0;
  const add = (/** @type {string} */ text) => {
    parts.push(text);
    length += text.length;
  };
  const walk = (/** @type {Node} */ parent, /** @type {boolean} */ pre) => {
    for (let node = parent.firstChild; node; node = node.nextSibling) {
      if (node instanceof Text) {
        nodes.push(node);
        starts.push(length);
        add(pre ? node.data : node.data.replace(/[\n\t\u00a0]/g, ' '));
      } else if (node instanceof Element && !node.matches(MD_FIND_SKIP)) {
        const inline = MD_FIND_INLINE.has(node.localName);
        if (!inline) add('\n');
        walk(node, pre || node.localName === 'pre');
        if (!inline) add('\n');
      }
    }
  };
  if (mdState.article) walk(mdState.article, false);
  mdFind.index = { text: parts.join(''), nodes, starts };
  return mdFind.index;
}

/** Index of the text node that holds text position `pos`. @param {number[]} starts @param {number} pos */
function mdFindNodeAt(starts, pos) {
  let lo = 0;
  let hi = starts.length;
  while (lo < hi) {
    const mid = (lo + hi) >> 1;
    if (starts[mid] <= pos) lo = mid + 1;
    else hi = mid;
  }
  return lo - 1;
}

/** @param {number} i index of a match @returns {DomRange} */
function mdFindRange(i) {
  const { nodes, starts } = mdFindIndex();
  const [from, to] = mdFind.matches[i];
  const a = mdFindNodeAt(starts, from);
  const b = mdFindNodeAt(starts, to - 1);
  const range = document.createRange();
  range.setStart(nodes[a], from - starts[a]);
  range.setEnd(nodes[b], to - starts[b]);
  return range;
}

/**
 * Finds every match of the query. The current match stays the current one; a new query goes on from it, and the first one
 * starts at the top of the view.
 * @param {boolean} reveal scroll to the current match (false: the article changed under the bar)
 */
function mdFindSearch(reveal) {
  const query = mdFind.input?.value ?? '';
  if (!mdFind.bar || mdFind.bar.hidden || !mdState.article) return;
  mdFind.matches = [];
  mdFind.current = -1;
  if (query) {
    const { text, nodes, starts } = mdFindIndex();
    const pattern = new RegExp(query.replace(/[\\^$.*+?()[\]{}|/]/g, '\\$&').replace(/[ \t\u00a0]/g, '[ \\t\\u00a0]'), 'giu');
    for (const m of text.matchAll(pattern)) {
      if (mdFind.matches.length === MD_FIND_MAX) break;
      mdFind.matches.push([m.index, m.index + m[0].length]);
    }
    if (mdFind.matches.length) {
      const at = mdFind.at;
      const node = at ? nodes.indexOf(at.node) : -1;
      if (at && node < 0) mdFind.current = mdFindSameMatch(at);
      else {
        const from = at ? starts[node] + at.offset : mdFindTopOfView();
        mdFind.current = Math.max(0, mdFind.matches.findIndex(([start]) => start >= from));
      }
    }
  } else mdFind.at = null;
  mdFindShow(reveal);
}

/**
 * The match that takes the place of the current one after its text was drawn again: between the nearest texts before and
 * after it that are still on the page, the one with the same number.
 * @param {NonNullable<typeof mdFind.at>} at
 */
function mdFindSameMatch(at) {
  const { text, nodes, starts } = mdFindIndex();
  const now = new Map(nodes.map((node, i) => [node, starts[i]]));
  const kept = (/** @type {Text | undefined} */ node) => !!node && now.has(node) && node.data.trim() !== ''; // blank ones are reused anywhere
  const end = at.nodes.length;
  let before = at.nodes.indexOf(at.node) - 1;
  while (before >= 0 && !kept(at.nodes[before])) before--;
  let after = before + 1;
  while (after < end && !kept(at.nodes[after])) after++;
  const length = before >= 0 ? at.nodes[before].data.length : 0;
  const oldFrom = before >= 0 ? at.starts[before] + length : 0;
  const from = before >= 0 ? (now.get(at.nodes[before]) ?? 0) + length : 0;
  const to = after < end ? (now.get(at.nodes[after]) ?? 0) : text.length;
  const first = mdFind.matches.findIndex(([start]) => start >= from);
  if (first < 0) return 0;
  const number = at.current - at.matches.findIndex(([start]) => start >= oldFrom);
  const last = mdFind.matches.filter(([start]) => start < to).length - 1;
  return last < first ? first : Math.min(first + number, last);
}

/** Text position of the first match that is not above the view. */
function mdFindTopOfView() {
  const top = mdState.view ? mdState.view.getBoundingClientRect().top : 0;
  let lo = 0;
  let hi = mdFind.matches.length;
  while (lo < hi) {
    const mid = (lo + hi) >> 1;
    const range = mdFindRange(mid);
    const cell = range.startContainer.parentElement;
    if (range.getBoundingClientRect().bottom - (cell ? mdHeadMoved(cell) + mdHeadOver(cell) : 0) <= top) lo = mid + 1;
    else hi = mid;
  }
  return lo < mdFind.matches.length ? mdFind.matches[lo][0] : 0;
}

/** Next (1) or previous (-1) match, round the end. @param {1 | -1} dir */
function mdFindStep(dir) {
  mdFind.typed?.flush();
  if (!mdFind.index) mdFindSearch(false); // the article changed a moment ago
  const total = mdFind.matches.length;
  if (!total) return;
  mdFind.current = (mdFind.current + dir + total) % total;
  mdFindShow(true);
}

/** The count, the painted matches and (with `reveal`) the scroll to the current one. @param {boolean} reveal */
function mdFindShow(reveal) {
  const { current, matches, input, count } = mdFind;
  const none = !matches.length && !!input?.value;
  if (count) count.textContent = matches.length ? `${current + 1} of ${matches.length}${matches.length === MD_FIND_MAX ? '+' : ''}` : none ? 'No results' : '';
  input?.classList.toggle('fv-invalid', none);
  mdFindPaint();
  if (current < 0) return;
  const range = mdFindRange(current);
  const node = /** @type {Text} */ (range.startContainer);
  const { nodes, starts } = mdFindIndex();
  mdFind.at = { node, offset: range.startOffset, current, matches, nodes, starts };
  if (reveal) mdFindReveal(range, node);
}

function mdFindPaint() {
  const registry = /** @type {Map<string, any>} */ (/** @type {unknown} */ (CSS.highlights));
  registry.delete('md-find');
  registry.delete('md-find-current');
  if (!mdFind.matches.length) return;
  const all = /** @type {Set<AbstractRange>} */ (/** @type {unknown} */ (new Highlight()));
  // Static ranges: the browser does not have to keep thousands of live ones up to date.
  mdFind.matches.forEach((_, i) => all.add(new StaticRange(mdFindRange(i))));
  registry.set('md-find', all);
  const one = new Highlight(mdFindRange(mdFind.current));
  one.priority = 1;
  registry.set('md-find-current', one);
}

/**
 * Scrolls the wide tables and code blocks around something sideways until it is in view.
 * @param {Element} from the innermost element that may scroll
 * @param {HTMLElement} view
 * @param {() => DOMRect} rect where it is now
 */
function mdScrollSideways(from, view, rect) {
  for (let el = /** @type {Element | null} */ (from); el && el !== view; el = el.parentElement) {
    if (el.scrollWidth <= el.clientWidth || !/auto|scroll/.test(getComputedStyle(el).overflowX)) continue;
    const box = el.getBoundingClientRect();
    const at = rect();
    if (at.left < box.left || at.right > box.right) el.scrollLeft += (at.left - box.left - box.width / 2) / mdCssZoom(el);
  }
}

/**
 * Scrolls a match into view (to the middle when it is outside), also sideways in a wide table or code block.
 * @param {DomRange} range
 * @param {Text} node
 */
function mdFindReveal(range, node) {
  const view = mdState.view;
  const parent = node.parentElement;
  if (!view || !parent) return;
  mdOpenDetails(node);
  mdScrollSideways(parent, view, () => range.getBoundingClientRect());
  const box = view.getBoundingClientRect();
  const at = range.getBoundingClientRect();
  // The find bar covers the top right corner, the header of a long table the top. A match in such a header: its own place.
  const covered = Math.max(mdFind.bar ? mdFind.bar.getBoundingClientRect().height : 0, mdHeadOver(parent));
  const moved = mdHeadMoved(parent);
  if (at.top - moved < box.top + covered || at.bottom - moved > box.bottom) view.scrollTop += at.top - moved - box.top - view.clientHeight / 2;
  // Held there while the blocks of a large document around it get their real height.
  const held = parent.closest('.md-long-table > thead')?.parentElement ?? parent;
  mdKeepScroll(view, mdState.scroll, held, held.getBoundingClientRect().top - box.top, null);
}

// ----- double-click -----

/** A double-click on these is their own. */
const MD_DOUBLE_CLICK_SKIP = 'a, area, button, input, select, textarea, label, summary, audio, video, .mermaid';

/** (fileStudio.markdown.doubleClickToTextEdit) Double-click in the text: Text edit at that line. @param {MouseEvent} event */
function mdOnDoubleClick(event) {
  const target = event.target instanceof Element ? event.target : null;
  if (!mdx.preview.doubleClickToTextEdit || !target || !mdState.article?.contains(target) || target.closest(MD_DOUBLE_CLICK_SKIP)) return;
  post({ type: 'setMode', mode: 'text', line: mdLineAtPoint(target, event.clientY) });
}

/** The source line at height `y` of the block `target` is in. @param {Element} target @param {number} y */
function mdLineAtPoint(target, y) {
  const el = target.closest('[data-source-line]');
  if (!el) return Math.floor(mdLineAtTop(mdState.view ? y - mdState.view.getBoundingClientRect().top : 0));
  const first = Number(el.getAttribute('data-source-line')) || 0;
  const lines = mdState.source.split(/\r\n|\r|\n/);
  let last = (mdPosList().find((p) => p.line > first)?.line ?? lines.length) - 1;
  while (last > first && !(lines[last] ?? '').trim()) last--; // blank lines after the block
  const box = el.getBoundingClientRect();
  const part = box.height > 0 ? (y - box.top) / box.height : 0;
  return clamp(first + Math.floor(part * (last - first + 1)), first, Math.max(first, last));
}

// ----- MARKDOWN: TOC -----
// (contract §9.4) The table of contents is a tree built from `toc` like the PDF outline: entries nest by level (a skipped
// level nests under the last open entry), collapse state is keyed `slug@line` and saved with `open` in the webview state
// (`markdownToc`), the tree is rebuilt on every update keeping the collapse state and the focus, a click or Enter scrolls
// (Preview: the heading; WYSIWYG: the heading's block), the heading in view is marked.

const MD_STATE_TOC_KEY = 'markdownToc';
const MD_TOC_MAX_DEPTH = 8;
/** A heading this close below the top of the view (the scroll padding) is the one in view. */
const MD_TOC_TOP_SLACK = 24;
/**
 * @typedef {{ entry: MdTocEntry, key: string, children: MdTocNode[] }} MdTocNode
 * @typedef {{ open: boolean, collapsed: Set<string> }} MdTocState
 */
/** @type {MdTocState} */
const mdTocState = { open: false, collapsed: new Set() };
const mdToc = {
  /** Key of the entry the roving tabindex is on. */
  active: '',
  /** Key of the entry of the heading in view. */
  current: '',
  /** @type {Map<string, HTMLElement>} */
  items: new Map(),
  /** @type {MdTocNode[]} */
  tree: [],
  raf: 0,
  /** The panel was opened: it scrolls to the marked entry also when the pointer or the focus is in it. */
  opened: false,
};

function mdTocInit() {
  try {
    const saved = /** @type {{ open?: unknown, collapsed?: unknown } | null | undefined} */ (getStateKey(MD_STATE_TOC_KEY));
    mdTocState.open = saved?.open === true;
    mdTocState.collapsed = new Set(Array.isArray(saved?.collapsed) ? saved.collapsed.filter((/** @type {unknown} */ k) => typeof k === 'string') : []);
  } catch {
    mdTocState.open = false;
    mdTocState.collapsed = new Set();
  }
  mdToc.active = '';
  mdToc.current = '';
  mdTocRebuild();
  mdTocShow(mdTocState.open, false);
  // The heading in view follows the scroll of the preview (and of the editor, see mdwOnScroll).
  const view = mdState.view;
  if (view) {
    view.addEventListener('scroll', mdTocCurrentSoon, { passive: true });
    onDispose(() => view.removeEventListener('scroll', mdTocCurrentSoon));
  }
}

function mdTocDispose() {
  cancelAnimationFrame(mdToc.raf);
  mdToc.items.clear();
  mdToc.tree = [];
}

function mdTocSave() {
  setStateKey(MD_STATE_TOC_KEY, { open: mdTocState.open, collapsed: [...mdTocState.collapsed] });
}

/** @param {MdTocEntry[]} toc @returns {MdTocNode[]} */
function mdTocTree(toc) {
  /** @type {MdTocNode[]} */
  const roots = [];
  /** @type {MdTocNode[]} */
  const stack = [];
  for (const entry of toc) {
    /** @type {MdTocNode} */
    const node = { entry, key: `${entry.slug}@${entry.line}`, children: [] };
    while (stack.length && stack[stack.length - 1].entry.level >= entry.level) stack.pop();
    (stack.length ? stack[stack.length - 1].children : roots).push(node);
    stack.push(node);
  }
  return roots;
}

/** @param {boolean} open @param {boolean} [save] */
function mdTocShow(open, save = true) {
  const frame = mdFrame;
  if (!frame) return;
  mdTocState.open = open;
  frame.toc.hidden = !open;
  frame.tocBtn.setAttribute('aria-pressed', String(open));
  if (save) mdTocSave();
  if (open) {
    mdToc.opened = true;
    mdTocCurrentSoon();
  }
}

function mdTocToggle() {
  const frame = mdFrame;
  if (!frame) return;
  const open = Boolean(frame.toc.hidden);
  mdTocShow(open);
  if (!open) return;
  // The focus starts at the entry of the reading place: the panel shows that one.
  mdTocMarkCurrent();
  const item = mdToc.items.get(mdTocShownKey(mdToc.current)) ?? mdToc.items.values().next().value;
  if (!item) return;
  mdTocRovingTo(item);
  item.focus({ preventScroll: true });
}

/** Rebuilds the tree from mdState.toc, keeping collapse state, focus and the heading in view. */
function mdTocRebuild() {
  const frame = mdFrame;
  if (!frame) return;
  const focused = document.activeElement instanceof HTMLElement && frame.toc.contains(document.activeElement) ? document.activeElement.dataset.key : undefined;
  const tree = mdTocTree(mdState.toc);
  // A collapsed entry whose line moved (an edit above it) is the one with the same slug.
  const keys = new Set();
  /** @type {Map<string, string>} */
  const bySlug = new Map();
  /** @param {MdTocNode[]} nodes */
  const walk = (nodes) => {
    for (const node of nodes) {
      keys.add(node.key);
      bySlug.set(node.entry.slug, node.key);
      walk(node.children);
    }
  };
  walk(tree);
  let changed = false;
  for (const key of [...mdTocState.collapsed]) {
    if (keys.has(key)) continue;
    mdTocState.collapsed.delete(key);
    const moved = bySlug.get(key.slice(0, key.lastIndexOf('@')));
    if (moved) mdTocState.collapsed.add(moved);
    changed = true;
  }
  if (changed) mdTocSave();
  mdToc.tree = tree;
  mdToc.items.clear();
  if (!keys.has(mdToc.active)) mdToc.active = tree.length ? tree[0].key : '';
  frame.toc.replaceChildren(
    tree.length
      ? mdTocBuildList(tree, 1)
      : h('p', { class: 'md-toc-empty' }, 'This document has no headings.'),
  );
  if (focused && mdToc.items.has(focused)) mdToc.items.get(focused)?.focus({ preventScroll: true });
  mdTocMarkCurrent();
}

/**
 * @param {MdTocNode[]} nodes
 * @param {number} level 1-based depth
 * @returns {HTMLElement}
 */
function mdTocBuildList(nodes, level) {
  const list = h('ul', { class: 'md-toc-list', role: level === 1 ? 'tree' : 'group', 'aria-label': level === 1 ? 'Table of contents' : null });
  if (level === 1) list.addEventListener('keydown', mdTocOnKeyDown);
  for (const node of nodes) {
    const children = node.children.length && level < MD_TOC_MAX_DEPTH ? node.children : [];
    const expanded = !mdTocState.collapsed.has(node.key);
    const row = h(
      'div',
      {
        class: 'md-toc-row',
        role: 'treeitem',
        tabindex: node.key === mdToc.active ? '0' : '-1',
        'aria-level': String(level),
        'aria-expanded': children.length ? String(expanded) : null,
        'aria-selected': 'false',
        dataset: { key: node.key, line: String(node.entry.line) },
        title: node.entry.text,
      },
      h('span', { class: 'md-toc-toggle', 'aria-hidden': 'true' }, children.length ? icon(ICONS.chevronRight) : null),
      h('span', { class: 'md-toc-text' }, node.entry.text || 'Untitled'),
    );
    row.addEventListener('click', (e) => {
      const toggle = e.target instanceof Element ? e.target.closest('.md-toc-toggle') : null;
      mdToc.active = node.key;
      if (toggle && children.length) mdTocSetExpanded(node, row, !(row.getAttribute('aria-expanded') === 'true'));
      else {
        mdTocGo(node.entry, row);
        mdTocCloseFloating();
      }
      mdTocRovingTo(row);
    });
    mdToc.items.set(node.key, row);
    const li = h('li', { class: 'md-toc-item', role: 'none' }, row);
    if (children.length) {
      const sub = mdTocBuildList(children, level + 1);
      sub.hidden = !expanded;
      li.append(sub);
    }
    list.append(li);
  }
  return list;
}

/** @param {HTMLElement} row */
function mdTocRovingTo(row) {
  for (const item of mdToc.items.values()) item.tabIndex = item === row ? 0 : -1;
  mdToc.active = row.dataset.key ?? mdToc.active;
}

/**
 * @param {MdTocNode} node
 * @param {HTMLElement} row
 * @param {boolean} expanded
 */
function mdTocSetExpanded(node, row, expanded) {
  row.setAttribute('aria-expanded', String(expanded));
  const sub = row.parentElement?.querySelector(':scope > ul');
  if (sub instanceof HTMLElement) sub.hidden = !expanded;
  if (expanded) mdTocState.collapsed.delete(node.key);
  else mdTocState.collapsed.add(node.key);
  mdTocSave();
  mdTocMarkCurrent(); // the mark goes to the parent, or back
}

/**
 * Tree keys like a VS Code tree: Up / Down previous / next entry shown, Right expands (or goes to the first child), Left
 * collapses (or goes to the parent), Home / End first / last entry shown, Enter / Space go to the heading.
 * @param {KeyboardEvent} e
 */
function mdTocOnKeyDown(e) {
  if (e.altKey || e.ctrlKey || e.metaKey || e.shiftKey || e.isComposing) return;
  const row = e.target instanceof HTMLElement ? e.target.closest('.md-toc-row') : null;
  if (!(row instanceof HTMLElement)) return;
  const shown = [...mdToc.items.values()].filter((item) => item.getClientRects().length > 0);
  const i = shown.indexOf(row);
  const node = mdTocFind(row.dataset.key ?? '');
  const expanded = row.getAttribute('aria-expanded');
  /** @type {HTMLElement | null | undefined} */
  let next = null;
  switch (e.key) {
    case 'ArrowDown':
      next = shown[i + 1];
      break;
    case 'ArrowUp':
      next = i > 0 ? shown[i - 1] : null;
      break;
    case 'Home':
      next = shown[0];
      break;
    case 'End':
      next = shown[shown.length - 1];
      break;
    case 'ArrowRight':
      if (node && expanded === 'false') mdTocSetExpanded(node, row, true);
      else if (expanded === 'true') next = /** @type {HTMLElement | null} */ (row.parentElement?.querySelector(':scope > ul > .md-toc-item > .md-toc-row') ?? null);
      break;
    case 'ArrowLeft':
      if (node && expanded === 'true') mdTocSetExpanded(node, row, false);
      else next = /** @type {HTMLElement | null} */ (row.parentElement?.parentElement?.closest('.md-toc-item')?.querySelector(':scope > .md-toc-row') ?? null);
      break;
    case 'Enter':
    case ' ':
      if (node) {
        mdTocGo(node.entry, row);
        mdTocCloseFloating();
      }
      e.preventDefault();
      return;
    case 'Escape':
      // Like a side drawer: closes the panel (the state is saved) and gives the focus back to the button that opened it.
      mdTocShow(false);
      mdFrame?.tocBtn.focus();
      e.preventDefault();
      e.stopPropagation();
      return;
    default:
      return;
  }
  e.preventDefault();
  e.stopPropagation();
  if (next) {
    mdTocRovingTo(next);
    next.focus();
  }
}

/** @param {string} key @param {MdTocNode[]} [nodes] @returns {MdTocNode | undefined} */
function mdTocFind(key, nodes = mdToc.tree) {
  for (const node of nodes) {
    if (node.key === key) return node;
    const inner = mdTocFind(key, node.children);
    if (inner) return inner;
  }
  return undefined;
}

/**
 * Scrolls to a heading: Preview the heading of the article, Edit its block.
 * The keyboard focus stays in the tree (the jump of an in-page link would move it to the heading).
 * @param {MdTocEntry} entry
 * @param {HTMLElement} [row] the entry's row
 */
function mdTocGo(entry, row) {
  if (mdState.mode === 'wysiwyg') {
    mdwScrollToLine(entry.line);
    return;
  }
  const article = mdState.article;
  if (!article) return;
  mdJump(() => mdScrollToFragment(article, encodeURIComponent(entry.slug), mdState.toc, mdState.scroll));
  if (row && document.activeElement !== row) row.focus({ preventScroll: true });
}

/**
 * On a narrow panel the table of contents floats over the text (viewer.css NARROW PANEL) and would cover the heading of a
 * jump: close it like a drawer, saved like a normal close (a later save of the collapse state would store it anyway),
 * and focus its button.
 */
function mdTocCloseFloating() {
  const frame = mdFrame;
  if (!frame || frame.toc.hidden || getComputedStyle(frame.toc).position !== 'absolute') return;
  mdTocShow(false);
  frame.tocBtn.focus({ preventScroll: true });
}

function mdTocCurrentSoon() {
  if (mdToc.raf || !mdFrame || mdFrame.toc.hidden) return;
  mdToc.raf = requestAnimationFrame(() => {
    mdToc.raf = 0;
    mdTocMarkCurrent();
  });
}

/** The entry shown for `key`: its own, or the nearest parent that is not in a collapsed one. @param {string} key */
function mdTocShownKey(key) {
  let shown = '';
  let nodes = mdToc.tree;
  const line = Number(key.slice(key.lastIndexOf('@') + 1));
  while (nodes.length) {
    // The entries are in document order: the last one that is not after `key` holds it.
    const node = nodes.filter((n) => n.entry.line <= line).pop();
    if (!node || !mdToc.items.has(node.key)) break;
    shown = node.key;
    if (shown === key || mdTocState.collapsed.has(shown)) break;
    nodes = node.children;
  }
  return shown;
}

/**
 * Scrolls the panel (never the document) so that the marked row is in view. Not under the pointer or the keyboard focus. The
 * focus a mouse click left on a row does not count: the panel would never follow again.
 * @param {HTMLElement} row
 */
function mdTocFollow(row) {
  const toc = mdFrame?.toc;
  if (!toc) return;
  if (!mdToc.opened && (toc.matches(':hover') || toc.querySelector(':focus-visible'))) return;
  mdToc.opened = false;
  const box = toc.getBoundingClientRect();
  const at = row.getBoundingClientRect();
  if (at.top < box.top || at.bottom > box.top + toc.clientHeight) toc.scrollTop += at.top - box.top - (toc.clientHeight - at.height) / 2;
}

/** Marks the entry of the last heading above the top of the view (`aria-current="location"`). */
function mdTocMarkCurrent() {
  const frame = mdFrame;
  if (!frame || frame.toc.hidden || !mdState.toc.length) return;
  const line = mdState.mode === 'wysiwyg' ? mdwLineAtTop() : mdLineAtTop(MD_TOC_TOP_SLACK);
  let current = mdState.toc[0];
  for (const entry of mdState.toc) {
    if (entry.line <= line) current = entry;
    else break;
  }
  mdToc.current = `${current.slug}@${current.line}`;
  const key = mdTocShownKey(mdToc.current);
  const row = mdToc.items.get(key);
  if (!row || (row.hasAttribute('aria-current') && !mdToc.opened)) return;
  for (const [k, item] of mdToc.items) {
    if (k === key) {
      item.setAttribute('aria-current', 'location');
      item.setAttribute('aria-selected', 'true');
    } else {
      item.removeAttribute('aria-current');
      item.setAttribute('aria-selected', 'false');
    }
  }
  mdTocFollow(row);
}

// ----- MARKDOWN: SOURCE LINE AT THE TOP -----
// The position of a source line is found with a binary search over the elements that carry `data-source-line` (only the
// ones that go forward: footnotes and alerts jump back), interpolated inside a block by its height. The table of
// contents uses it to mark the heading in view. (0.2.1: the Split mode and its scroll sync were removed.)

const mdPos = {
  /** @type {{ line: number, el: HTMLElement }[] | null} */
  list: null,
  /** @type {MutationObserver | null} */
  observer: null,
};

function mdPosInit() {
  const article = mdState.article;
  if (!article) return;
  mdPos.observer = new MutationObserver(() => (mdPos.list = null));
  mdPos.observer.observe(article, { childList: true });
  mdPos.list = null;
}

function mdPosDispose() {
  mdPos.observer?.disconnect();
  mdPos.observer = null;
  mdPos.list = null;
}

/** A markdownUpdate may have patched the article: the element list is made again when needed. */
function mdPosOnUpdate() {
  mdPos.list = null;
}

/** The elements of the article with a source line, in document order, only those whose line does not go back. */
function mdPosList() {
  if (mdPos.list) return mdPos.list;
  /** @type {{ line: number, el: HTMLElement }[]} */
  const list = [];
  const article = mdState.article;
  if (article) {
    let last = -1;
    for (const el of article.querySelectorAll('[data-source-line]')) {
      const line = Number(el.getAttribute('data-source-line'));
      if (!Number.isInteger(line) || line < last || !(el instanceof HTMLElement)) continue;
      // the first element of a line only: a block and its first child share the line
      if (line === last && list.length) continue;
      list.push({ line, el });
      last = line;
    }
  }
  mdPos.list = list;
  return list;
}

/** Top of `el` in the scroller's content coordinates. @param {HTMLElement} view @param {Element} el */
function mdElementTop(view, el) {
  if (el instanceof HTMLImageElement && el.hidden) el = el.parentElement ?? el; // a missing image: its box
  return el.getBoundingClientRect().top - view.getBoundingClientRect().top + view.scrollTop;
}

/** The last element of mdPosList that starts at or before a source line. @param {number} line */
function mdPosAt(line) {
  const list = mdPosList();
  let lo = 0;
  let hi = list.length;
  while (lo < hi) {
    const mid = (lo + hi) >> 1;
    if (list[mid].line <= line) lo = mid + 1;
    else hi = mid;
  }
  return lo ? list[lo - 1] : null;
}

/** The source line of the first code line of a block: after the line of a fence. @param {{ line: number, el: Element }} at */
function mdFirstCodeLine({ line, el }) {
  if (el.tagName !== 'PRE') return line;
  const at = mdwOffsetOfLine(mdState.source, line);
  return /^[^\r\n]*(?:`{3}|~{3})/.test(mdState.source.slice(at, at + 1000)) ? line + 1 : line;
}

/**
 * Where the lines of a code block are (px on the screen), when `el` is one; long lines that wrap make it less exact.
 * @param {Element} el
 * @param {number} first source line of its first code line
 */
function mdCodeLines(el, first) {
  const code = el.tagName === 'PRE' ? el.querySelector('code') : null;
  if (!code) return null;
  const count = (code.textContent ?? '').replace(/\r?\n$/, '').split('\n').length;
  const zoom = mdCssZoom(el);
  const style = getComputedStyle(el);
  const [above, below] = [parseFloat(style.paddingTop) || 0, parseFloat(style.paddingBottom) || 0];
  const start = el.getBoundingClientRect().top + (el.clientTop + above) * zoom;
  const step = ((el.clientHeight - above - below) * zoom) / count;
  return {
    first,
    /** @param {number} line */
    top: (line) => start + clamp(line - first, 0, count - 1) * step,
    /** @param {number} y */
    line: (y) => (y < start || !(step > 0) ? null : first + Math.min((y - start) / step, count)),
  };
}

/**
 * The source line (fractional) at the top of the preview (`slack` px below the very top: the table of contents counts a
 * heading that a jump left a little below the top, because of the scroll padding, as the one in view).
 * @param {number} [slack]
 * @returns {number}
 */
function mdLineAtTop(slack = 0) {
  const view = mdState.view;
  if (!view) return 0;
  const list = mdPosList();
  if (!list.length) return 0;
  const y = view.scrollTop + 1 + slack;
  let lo = 0;
  let hi = list.length;
  while (lo < hi) {
    const mid = (lo + hi) >> 1;
    if (mdElementTop(view, list[mid].el) <= y) lo = mid + 1;
    else hi = mid;
  }
  const i = lo - 1;
  if (i < 0) return 0;
  const top = mdElementTop(view, list[i].el);
  const next = list[i + 1];
  const inCode = list[i].el.tagName === 'PRE' ? mdCodeLines(list[i].el, mdFirstCodeLine(list[i]))?.line(y - view.scrollTop + view.getBoundingClientRect().top) : null;
  if (inCode) return next ? Math.min(inCode, next.line) : inCode;
  if (!next) return list[i].line;
  const span = mdElementTop(view, next.el) - top;
  const fraction = span > 0 ? clamp((y - top) / span, 0, 1) : 0;
  return list[i].line + fraction * (next.line - list[i].line);
}

// ----- MARKDOWN: WYSIWYG ENGINE -----
// (v0.2.0, P6; contract §9.3; port of the s2-markdown spike's engine.js) The block engine that makes WYSIWYG editing
// minimal: the host sends the exact source and its top-level blocks (markdown-it token.map, `markdownBlocks`); this code
// builds the editor document block by block with Milkdown's own parser, remembers which source range each node came
// from, and later turns the changed region(s) into `MdTextEdit`s (UTF-16 offsets of the document text, each with the text
// it replaces). Blocks that Milkdown cannot round-trip exactly (`serialize(parse(text)) !== text`) and the host's `fixed`
// kinds (front matter, HTML, footnotes, math, alerts, indented code, "depends on context") are shown as protected raw
// text (`fs_raw`), never parsed or re-serialized. The functions are pure: the Milkdown modules are passed in (`mw`, see
// mdwLoad); nothing here touches the DOM or the host.

/**
 * @typedef {object} MdwItem  one block of the source and the editor nodes made from it
 * @property {number} start  UTF-16 offset in `source`
 * @property {number} end
 * @property {string} kind
 * @property {any} opts  serializer options read from the block's own text (bullet, fence, ...)
 * @property {any[]} nodes  ProseMirror nodes (an untouched node keeps its identity)
 * @property {boolean} raw  shown as protected raw text
 * @property {string} [why]  why it is raw
 * @typedef {{ source: string, eol: string, items: MdwItem[], loadedDoc?: any, stats?: { blocks: number, editable: number, raw: number, fails: { kind: string, text: string, out: string }[] } }} MdwModel
 */

/** @param {string} s */
const mdwNl = (s) => s.replace(/\r\n?/g, '\n');
/** @param {number} c UTF-16 unit */
const mdwIsLow = (c) => c >= 0xdc00 && c <= 0xdfff;

/**
 * The editor's own node types: `fs_raw` (a protected block: exact Markdown text, edited as plain text) and the plugins
 * that guard the editor: no undo / redo of its own (the document's undo is VS Code's), no uploads, pasted HTML sanitized,
 * pasted files refused, relative images shown through the resource base (display only, the file keeps the written path).
 * @param {MdwModules} mw
 * @param {{ onChange: () => void, onRefuse: (text: string) => void, resolveImage: (src: string) => string }} hooks
 * @returns {any[]} plugins for `editor.use`
 */
function mdwPlugins(mw, hooks) {
  const { $node, $prose } = mw.utils;
  const { Plugin } = mw.proseState;
  const fsRaw = $node('fs_raw', () => ({
    content: 'text*',
    group: 'block',
    code: true,
    marks: '',
    defining: true,
    isolating: true,
    attrs: { kind: { default: '' } },
    parseDOM: [{ tag: 'pre.fs-raw', preserveWhitespace: 'full' }],
    toDOM: (/** @type {any} */ node) => ['pre', { class: 'fs-raw', 'data-kind': node.attrs.kind, spellcheck: 'false' }, ['code', 0]],
    parseMarkdown: { match: () => false, runner: () => {} },
    toMarkdown: {
      match: (/** @type {any} */ n) => n.type.name === 'fs_raw',
      runner: (/** @type {any} */ state, /** @type {any} */ node) => {
        state.addNode('html', undefined, node.textContent);
      },
    },
  }));
  const guard = $prose(
    () =>
      new Plugin({
        props: {
          // Pasted HTML goes through DOMPurify (scripts, styles, event handlers, forms are dropped).
          transformPastedHTML: (/** @type {string} */ html) => sanitize(html),
          handlePaste: (/** @type {any} */ _view, /** @type {ClipboardEvent} */ event) => {
            if (event.clipboardData && event.clipboardData.files && event.clipboardData.files.length > 0) {
              hooks.onRefuse('Pasting files is not supported here; add the image as a Markdown link.');
              return true;
            }
            return false;
          },
          handleDrop: (/** @type {any} */ _view, /** @type {DragEvent} */ event) => {
            if (event.dataTransfer && event.dataTransfer.files && event.dataTransfer.files.length > 0) {
              hooks.onRefuse('Dropping files is not supported here; add the image as a Markdown link.');
              return true;
            }
            return false;
          },
          // A relative image path is shown through the document's resource base. Only the displayed `src` changes: the node (and
          // so the Markdown) keeps the path as written. The picture is made with its final `src`: no request for the raw path.
          nodeViews: {
            image: (/** @type {any} */ node) => {
              const img = document.createElement('img');
              /** @param {any} n */
              const show = (n) => {
                img.setAttribute('src', hooks.resolveImage(String(n.attrs.src ?? '')));
                img.setAttribute('alt', String(n.attrs.alt ?? ''));
                if (n.attrs.title) img.setAttribute('title', String(n.attrs.title));
                else img.removeAttribute('title');
              };
              show(node);
              return {
                dom: img,
                update: (/** @type {any} */ next) => {
                  if (next.type !== node.type) return false;
                  node = next;
                  show(next);
                  return true;
                },
                ignoreMutation: () => true,
              };
            },
          },
        },
        view: () => ({
          // (0.2.1, B2) An identity check, not `doc.eq`: a deep compare of a big document on every key press was a main cost. A
          // transaction that gave an equal document only schedules one flush that finds no edit.
          update: (/** @type {any} */ view, /** @type {any} */ prev) => {
            if (view.state.doc !== prev.doc) hooks.onChange();
          },
        }),
      }),
  );
  // (0.2.1, D3) Crepe's table block answers the first click in a cell by selecting the cell's first paragraph (a node
  // selection: no caret, only a thin outline). A click that does this becomes a caret at the click point.
  const cellCaret = $prose(() => {
    const { TextSelection, NodeSelection } = mw.proseState;
    /** @type {any} */
    let editorView = null;
    /** @type {{ x: number, y: number, at: number } | null} */
    let click = null;
    const remember = (/** @type {MouseEvent} */ e) => {
      click = { x: e.clientX, y: e.clientY, at: performance.now() };
    };
    return new Plugin({
      view: (/** @type {any} */ view) => {
        editorView = view;
        view.dom.addEventListener('mousedown', remember, true);
        return {
          destroy: () => {
            view.dom.removeEventListener('mousedown', remember, true);
            editorView = null;
          },
        };
      },
      appendTransaction: (/** @type {readonly any[]} */ trs, /** @type {any} */ _old, /** @type {any} */ state) => {
        const sel = state.selection;
        if (!click || !editorView || !(sel instanceof NodeSelection) || trs.some((tr) => tr.docChanged)) return null;
        const parent = sel.$from.parent.type.name;
        if (!sel.node.isTextblock || (parent !== 'table_cell' && parent !== 'table_header')) return null;
        const at = performance.now() - click.at < MD_CELL_CLICK_MS ? editorView.posAtCoords({ left: click.x, top: click.y }) : null;
        click = null;
        if (!at) return null;
        const pos = at.pos >= sel.from + 1 && at.pos <= sel.to - 1 ? at.pos : sel.to - 1;
        return state.tr.setSelection(TextSelection.create(state.doc, pos));
      },
    });
  });
  // (0.2.1, B2) The lite editor (viewer.css: blocks away from the view are not drawn). The block with the selection is drawn
  // (`md-sel`: the table buttons stick out of it; the caret gives no :focus-within). After the load, idle steps mark the
  // other blocks (`md-drawn`); at the end the lite class goes, so scrolling and Select all cost what they cost in a normal
  // document. Not decorations: a changed decoration made ProseMirror draw the blocks again (200 ms a step).
  const liteDraw = $prose(
    () =>
      new Plugin({
        view: (/** @type {any} */ view) => {
          const lite = mdw.lite;
          let handle = 0;
          let next = 0;
          let done = !lite;
          /** @type {Element | null} */
          let sel = null;
          const holder = () => view.dom.closest('.md-wysiwyg-editor');
          // A class is not content: ProseMirror's own DOM observer is paused, as when ProseMirror itself draws, so the change
          // is never read back as an edit. Without that (internal) observer API nothing is marked: the editor stays lite.
          const mark = (/** @type {() => void} */ fn) => {
            const observer = view.domObserver;
            if (!observer || typeof observer.stop !== 'function' || typeof observer.start !== 'function') return;
            observer.stop();
            try {
              fn();
            } finally {
              observer.start();
            }
          };
          const stop = () => {
            cancelIdleCallback(handle);
            handle = 0;
          };
          const step = () => {
            handle = 0;
            if (done) return;
            const kids = view.dom.children;
            if (next >= kids.length) {
              done = true;
              holder()?.classList.remove('md-wysiwyg-lite');
              return;
            }
            mark(() => {
              for (const end = Math.min(kids.length, next + MD_LITE_DRAW_STEP); next < end; next++) kids[next].classList.add('md-drawn');
            });
            handle = requestIdleCallback(step, { timeout: MD_LITE_DRAW_TIMEOUT_MS });
          };
          const select = () => {
            const $head = view.state.selection.$head;
            const dom = !done && $head.depth ? view.nodeDOM($head.before(1)) : null;
            if (dom === sel) return;
            mark(() => {
              sel?.classList.remove('md-sel');
              if (dom instanceof Element) dom.classList.add('md-sel');
            });
            sel = dom instanceof Element ? dom : null;
          };
          mdw.draw = {
            reset: () => {
              stop();
              if (!lite) return;
              done = false;
              next = 0;
              holder()?.classList.add('md-wysiwyg-lite');
              mark(() => {
                for (const el of view.dom.querySelectorAll(':scope > .md-drawn')) el.classList.remove('md-drawn');
              });
            },
            start: () => {
              stop();
              if (!done) handle = requestIdleCallback(step, { timeout: MD_LITE_DRAW_TIMEOUT_MS });
            },
          };
          return {
            update: select,
            destroy: () => {
              stop();
              mdw.draw = null;
            },
          };
        },
      }),
  );
  return [fsRaw, guard, cellCaret, liteDraw];
}

/**
 * serialize(parse(text)) with the editor's own pipeline.
 * @param {any} editor
 * @param {MdwModules} mw
 * @param {string} text
 */
function mdwRoundTrip(editor, mw, text) {
  const { parserCtx, serializerCtx } = mw.core;
  return editor.action((/** @type {any} */ ctx) => ctx.get(serializerCtx)(ctx.get(parserCtx)(text)));
}

/**
 * Style options read from a block's own source, so a re-serialized block keeps the author's markers (bullet - * +, ordered
 * . or ), thematic break, fence character, setext headings, compact tables). Emphasis / strong markers are kept per mark
 * by Milkdown.
 * @param {string} text
 * @param {string} kind
 * @returns {Record<string, any>}
 */
function mdwStyleOf(text, kind) {
  /** @type {Record<string, any>} */
  const o = {};
  /** @type {RegExpExecArray | null} */
  let m;
  if (/list/.test(kind) && (m = /^[ \t>]*([-*+])[ \t]/m.exec(text))) o.bullet = m[1];
  if (/list/.test(kind) && (m = /^[ \t>]*\d+([.)])[ \t]/m.exec(text))) o.bulletOrdered = m[1];
  if (kind === 'hr' && (m = /^ {0,3}([-*_])/.exec(text))) {
    o.rule = m[1];
    o.ruleRepetition = text.split(m[1]).length - 1;
    o.ruleSpaces = /[-*_][ \t]+[-*_]/.test(text);
  }
  if (kind === 'fence' && /^ {0,3}~/.test(text)) o.fence = '~';
  if (kind === 'heading' && /\n *(=+|-+) *$/.test(text)) o.setext = true;
  if (kind === 'table') {
    // A hand-written compact table (rows of different length) is written back compact, an aligned one aligned.
    const lens = text.split('\n').map((l) => l.length);
    if (lens.some((l) => l !== lens[0])) o.gfm = { tablePipeAlign: false };
  }
  return o;
}

/** @type {WeakMap<object, Map<string, any>>} */
const mdwSerializers = new WeakMap();

/**
 * The editor's serializer, or one with these stringify options. The attachers are found by object identity (the same
 * `remark-stringify` / `remark-gfm` modules Milkdown uses); each gets a NEW options object, so the editor's own serializer
 * is not changed.
 * @param {MdwModules} mw
 * @param {any} ctx
 * @param {Record<string, any> | undefined} opts
 */
function mdwSerializerFor(mw, ctx, opts) {
  const { serializerCtx, schemaCtx, remarkCtx } = mw.core;
  if (!opts || !Object.keys(opts).length) return ctx.get(serializerCtx);
  let cache = mdwSerializers.get(ctx);
  if (!cache) mdwSerializers.set(ctx, (cache = new Map()));
  const key = JSON.stringify(opts);
  let serializer = cache.get(key);
  if (!serializer) {
    const base = ctx.get(remarkCtx);
    const stringify = mw.remarkStringify.default;
    const gfmPlugin = mw.remarkGfm.default;
    if (!base.attachers.some((/** @type {any[]} */ [p]) => p === stringify)) throw new Error('remark-stringify instance mismatch');
    // A copy of the processor with a NEW options object for the stringify step (unified's use() would merge into, and so
    // change, the options object the editor's own serializer still uses).
    const copy = base();
    const i = copy.attachers.findIndex((/** @type {any[]} */ [p]) => p === stringify);
    const { gfm, ...own } = opts;
    copy.attachers[i] = [stringify, { ...(copy.attachers[i][1] || {}), ...own }];
    if (gfm) {
      const g = copy.attachers.findIndex((/** @type {any[]} */ [p]) => p === gfmPlugin);
      if (g < 0) throw new Error('remark-gfm instance mismatch');
      copy.attachers[g] = [gfmPlugin, { ...(copy.attachers[g][1] || {}), ...gfm }];
    }
    serializer = mw.transformer.SerializerState.create(ctx.get(schemaCtx), copy);
    cache.set(key, serializer);
  }
  return serializer;
}

/**
 * Whether the editor's serializer is built from the same remark modules this script imports (identity), the check the
 * engine's style options rely on.
 * @param {any} editor
 * @param {MdwModules} mw
 */
function mdwCheckIdentity(editor, mw) {
  return editor.action((/** @type {any} */ ctx) => {
    const attachers = ctx.get(mw.core.remarkCtx).attachers;
    const has = (/** @type {unknown} */ plugin) => attachers.some((/** @type {any[]} */ [p]) => p === plugin);
    return has(mw.remarkStringify.default) && has(mw.remarkGfm.default);
  });
}

/**
 * A table's delimiter row is written back as the author wrote it when it means the same (column count + alignment).
 * @param {string} out
 * @param {string} old
 */
function mdwKeepTableDelimiters(out, old) {
  const row = (/** @type {string} */ t) => t.split('\n')[1];
  const cells = (/** @type {string} */ l) => l.trim().replace(/^\|/, '').replace(/\|$/, '').split('|').map((c) => c.trim());
  const align = (/** @type {string} */ c) => (c.startsWith(':') ? 'l' : '') + (c.endsWith(':') ? 'r' : '');
  const x = row(out);
  const y = row(old);
  if (x === undefined || y === undefined || x === y || !/^[\s|:-]+$/.test(x) || !/^[\s|:-]+$/.test(y)) return out;
  const cx = cells(x);
  const cy = cells(y);
  if (cx.length !== cy.length || cx.some((c, i) => align(c) !== align(cy[i]))) return out;
  const lines = out.split('\n');
  lines[1] = y;
  return lines.join('\n');
}

/**
 * (0.2.1, B7) A setext heading's underline ("=====" / "-----") is written back as the author wrote it when it is the same
 * kind (= or -): the serializer makes it as long as the text, which would change a line the user did not edit.
 * @param {string} out serialized heading
 * @param {string} old the heading as it was in the source
 */
function mdwKeepSetextUnderline(out, old) {
  const under = /\n( *(=+|-+) *)$/;
  const x = under.exec(out);
  const y = under.exec(old);
  if (!x || !y || x[2][0] !== y[2][0]) return out;
  return out.slice(0, x.index + 1) + y[1];
}

/**
 * (0.2.1, B7) Whether a block written as `node` starts a new block even right after a paragraph line (an ATX heading or a
 * fenced code block), so no blank line has to be added before it.
 * @param {any} node
 * @param {Record<string, any> | undefined} opts
 */
function mdwStartsBlockNode(node, opts) {
  const name = node.type.name;
  return (name === 'heading' && !(opts && opts.setext)) || name === 'code_block';
}

/**
 * (0.2.1, B7) Whether the source text of a block starts with an ATX heading marker or a code fence: a paragraph line above it
 * is not joined to it, whatever the paragraph says.
 * @param {string} text
 */
function mdwStartsBlockText(text) {
  return /^ {0,3}(#{1,6}([ \t]|\r?\n|$)|`{3,}|~{3,})/.test(text);
}

/**
 * @param {MdwModules} mw
 * @param {any} ctx
 * @param {any[]} nodes
 * @param {Record<string, any> | undefined} opts
 */
function mdwSerializeNodes(mw, ctx, nodes, opts) {
  const doc = ctx.get(mw.core.schemaCtx).topNodeType.create(null, nodes);
  return mdwSerializerFor(mw, ctx, opts)(doc).replace(/\n$/, '');
}

/**
 * Builds the editor document block by block and makes it the editor's state. Each item keeps the exact source range of
 * its block and the nodes made from it (load-time objects: an untouched node keeps its identity).
 * @param {any} editor
 * @param {MdwModules} mw
 * @param {string} source exact document text
 * @param {MdSourceBlock[]} blocks from the host
 * @param {string} eol '\n' or '\r\n'
 * @returns {MdwModel}
 */
function mdwLoadModel(editor, mw, source, blocks, eol) {
  const { parserCtx, schemaCtx } = mw.core;
  return editor.action((/** @type {any} */ ctx) => {
    const schema = ctx.get(schemaCtx);
    const parse = ctx.get(parserCtx);
    /** @type {MdwItem[]} */
    const items = [];
    const stats = mdwNewStats(blocks.length);
    for (const b of blocks) items.push(mdwBuildItem(ctx, mw, schema, parse, source, b, stats));
    return mdwApplyItems(ctx, mw, source, eol, items, stats);
  });
}

/**
 * (0.2.1, B2) The same as mdwLoadModel, but in short steps: the page gets its turn between them (a Loading state with progress,
 * no frozen UI), and `alive()` false stops the work (the view was left or replaced). Resolves null when stopped.
 * @param {any} editor
 * @param {MdwModules} mw
 * @param {string} source
 * @param {MdSourceBlock[]} blocks
 * @param {string} eol
 * @param {(done: number, total: number) => void} onProgress
 * @param {() => boolean} alive
 * @returns {Promise<MdwModel | null>}
 */
async function mdwLoadModelSteps(editor, mw, source, blocks, eol, onProgress, alive) {
  const { parserCtx, schemaCtx } = mw.core;
  /** @type {MdwItem[]} */
  const items = [];
  const stats = mdwNewStats(blocks.length);
  let at = 0;
  while (at < blocks.length) {
    const until = performance.now() + MD_WYSIWYG_STEP_MS;
    editor.action((/** @type {any} */ ctx) => {
      const schema = ctx.get(schemaCtx);
      const parse = ctx.get(parserCtx);
      while (at < blocks.length && (performance.now() < until || at % 8 !== 0)) items.push(mdwBuildItem(ctx, mw, schema, parse, source, blocks[at++], stats));
    });
    onProgress(at, blocks.length);
    await new Promise((resolve) => window.setTimeout(resolve, 0));
    if (!alive()) return null;
  }
  // The nodes go into the editor in steps too (a big document is one long DOM build otherwise).
  const { editorViewCtx } = mw.core;
  const all = items.flatMap((i) => i.nodes);
  if (all.length <= MD_WYSIWYG_STEP_NODES) return editor.action((/** @type {any} */ ctx) => mdwApplyItems(ctx, mw, source, eol, items, stats));
  mdw.loading = true;
  try {
    let at = 0;
    let size = MD_WYSIWYG_STEP_NODES;
    while (at < all.length) {
      const started = performance.now();
      const chunk = all.slice(at, at + size);
      editor.action((/** @type {any} */ ctx) => {
        const view = ctx.get(editorViewCtx);
        const tr = at === 0 ? view.state.tr.replaceWith(0, view.state.doc.content.size, chunk) : view.state.tr.insert(view.state.doc.content.size, chunk);
        view.dispatch(tr.setMeta('addToHistory', false));
      });
      at += chunk.length;
      onProgress(items.length, items.length);
      // About one step of MD_WYSIWYG_STEP_MS: the next chunk is as big as that time allows.
      size = Math.max(10, Math.min(400, Math.round((size * MD_WYSIWYG_STEP_MS) / Math.max(1, performance.now() - started))));
      await new Promise((resolve) => window.setTimeout(resolve, 0));
      if (!alive()) return null;
    }
  } finally {
    mdw.loading = false;
  }
  return editor.action((/** @type {any} */ ctx) => {
    const view = ctx.get(editorViewCtx);
    return { source, eol, items, stats, loadedDoc: view.state.doc };
  });
}

/** @param {number} blocks */
function mdwNewStats(blocks) {
  return { blocks, editable: 0, raw: 0, fails: /** @type {{ kind: string, text: string, out: string }[]} */ ([]) };
}

/**
 * The editor nodes of one source block (or one protected raw node) and the bookkeeping item for it.
 * @param {any} ctx
 * @param {MdwModules} mw
 * @param {any} schema
 * @param {any} parse
 * @param {string} source
 * @param {MdSourceBlock} b
 * @param {{ blocks: number, editable: number, raw: number, fails: { kind: string, text: string, out: string }[] }} stats
 * @returns {MdwItem}
 */
function mdwBuildItem(ctx, mw, schema, parse, source, b, stats) {
  const text = mdwNl(source.slice(b.start, b.end));
  /** @type {any[] | null} */
  let nodes = null;
  let why = b.fixed ? b.reason : undefined;
  /** @type {Record<string, any> | undefined} */
  let opts;
  if (!b.fixed) {
    try {
      const d = parse(text);
      opts = mdwStyleOf(text, b.kind);
      const out = mdwKeepTableDelimiters(mdwSerializerFor(mw, ctx, opts)(d).replace(/\n$/, ''), text);
      if (out === text && d.childCount > 0) {
        nodes = [];
        d.forEach((/** @type {any} */ n) => nodes?.push(n));
      } else {
        why = 'round trip';
        if (stats.fails.length < 50) stats.fails.push({ kind: b.kind, text: text.slice(0, 200), out: out.slice(0, 200) });
      }
    } catch (err) {
      why = `parse error ${mdErrorMessage(err)}`;
    }
  }
  if (nodes) stats.editable++;
  else {
    stats.raw++;
    nodes = [schema.nodes.fs_raw.create({ kind: b.kind }, text ? schema.text(text) : null)];
  }
  return { start: b.start, end: b.end, kind: b.kind, opts, nodes, raw: why !== undefined, ...(why === undefined ? {} : { why }) };
}

/**
 * Makes the items the editor's document (one transaction) and returns the model.
 * @param {any} ctx
 * @param {MdwModules} mw
 * @param {string} source
 * @param {string} eol
 * @param {MdwItem[]} items
 * @param {NonNullable<MdwModel['stats']>} stats
 * @returns {MdwModel}
 */
function mdwApplyItems(ctx, mw, source, eol, items, stats) {
const { editorViewCtx, schemaCtx } = mw.core;
const schema = ctx.get(schemaCtx);
const all = items.flatMap((i) => i.nodes);
if (!all.length) all.push(schema.nodes.paragraph.create());
const view = ctx.get(editorViewCtx);
// The whole document is replaced by one transaction (not a new EditorState): the plugin views of the editor (cursor,
// tooltips, ...) stay, so the focus and the toolbar are not lost on a reload. The nodes keep their identity.
mdw.loading = true;
try {
  view.dispatch(view.state.tr.replaceWith(0, view.state.doc.content.size, all).setMeta('addToHistory', false));
} finally {
  mdw.loading = false;
}
return { source, eol, items, stats, loadedDoc: view.state.doc };
}

/**
 * Longest increasing subsequence of pairs [oldIndex, newIndex] sorted by newIndex.
 * @param {number[][]} pairs
 * @returns {number[][]}
 */
function mdwLisPairs(pairs) {
  /** @type {number[]} */
  const tails = [];
  /** @type {number[]} */
  const prev = new Array(pairs.length);
  for (let i = 0; i < pairs.length; i++) {
    let lo = 0;
    let hi = tails.length;
    while (lo < hi) {
      const m = (lo + hi) >> 1;
      if (pairs[tails[m]][0] < pairs[i][0]) lo = m + 1;
      else hi = m;
    }
    prev[i] = lo > 0 ? tails[lo - 1] : -1;
    tails[lo] = i;
  }
  /** @type {number[][]} */
  const out = [];
  for (let i = tails.length ? tails[tails.length - 1] : -1; i >= 0; i = prev[i]) out.push(pairs[i]);
  return out.reverse();
}

/**
 * Text edits that turn model.source into the Markdown of the current editor document. Untouched blocks (same node
 * objects, same order) are never serialized; each changed region is serialized and trimmed to its common prefix / suffix.
 * `next` is the model after the edits (committed when the host accepts them).
 * @param {any} editor
 * @param {MdwModules} mw
 * @param {MdwModel} model
 * @returns {{ edits: MdTextEdit[], next: MdwModel }}
 */
function mdwComputeEdits(editor, mw, model) {
  return editor.action((/** @type {any} */ ctx) => {
    const doc = ctx.get(mw.core.editorViewCtx).state.doc;
    /** @type {any[]} */
    const cur = [];
    doc.forEach((/** @type {any} */ n) => cur.push(n));
    /** @type {{ node: any, ii: number }[]} */
    const flat = [];
    model.items.forEach((it, ii) => it.nodes.forEach((n) => flat.push({ node: n, ii })));
    const where = new Map(cur.map((n, i) => [n, i]));
    /** @type {number[][]} */
    const pairs = [];
    /** @type {Set<number>} */
    const usedNew = new Set();
    /** @type {number[]} */
    const unmatchedOld = [];
    flat.forEach((f, oi) => {
      const ni = where.get(f.node);
      if (ni !== undefined && !usedNew.has(ni)) {
        pairs.push([oi, ni]);
        usedNew.add(ni);
      } else unmatchedOld.push(oi);
    });
    // Second chance: plugins (e.g. the heading-id sync) replace nodes without changing their Markdown. Match the rest by
    // a structural key without the derived `id` attribute.
    if (unmatchedOld.length) {
      const keyOf = (/** @type {any} */ n) => JSON.stringify(n.toJSON(), (k, v) => (k === 'id' ? undefined : v));
      /** @type {Map<string, number[]>} */
      const freeNew = new Map();
      cur.forEach((n, ni) => {
        if (usedNew.has(ni)) return;
        const k = keyOf(n);
        const list = freeNew.get(k);
        if (list) list.push(ni);
        else freeNew.set(k, [ni]);
      });
      for (const oi of unmatchedOld) {
        const list = freeNew.get(keyOf(flat[oi].node));
        if (list && list.length) {
          const ni = /** @type {number} */ (list.shift());
          pairs.push([oi, ni]);
        }
      }
    }
    pairs.sort((a, b) => a[1] - b[1]);
    const kept = mdwLisPairs(pairs);
    const keptOld = new Set(kept.map((p) => p[0]));
    const intact = model.items.map(() => true);
    flat.forEach((f, oi) => {
      if (!keptOld.has(oi)) intact[f.ii] = false;
    });
    // An intact item must also map to consecutive new nodes.
    const newIndexOfOld = new Map(kept.map((p) => /** @type {[number, number]} */ ([p[0], p[1]])));
    /** @type {{ ii: number, from: number, to: number }[]} */
    const anchors = [];
    let oi = 0;
    model.items.forEach((it, ii) => {
      const first = oi;
      oi += it.nodes.length;
      if (!intact[ii]) return;
      const from = /** @type {number} */ (newIndexOfOld.get(first));
      const to = /** @type {number} */ (newIndexOfOld.get(oi - 1)) + 1;
      if (to - from !== it.nodes.length || (anchors.length && from < anchors[anchors.length - 1].to)) return;
      anchors.push({ ii, from, to });
    });
    const eol = model.eol;
    const src = model.source;
    const sep = eol + eol;
    /** @type {MdTextEdit[]} */
    const edits = [];
    /** @type {MdwItem[]} */
    const next = [];
    let delta = 0;
    /** @type {{ ii: number, from: number, to: number } | null} */
    let prev = null;
    /** @type {Record<string, any> | undefined} */
    let emitOpts;
    /**
     * @param {number} start
     * @param {number} end
     * @param {string} ins
     * @param {any[] | null} newNodes
     * @param {number} [itemOffsetInIns]
     * @param {number} [itemLen]
     */
    const emit = (start, end, ins, newNodes, itemOffsetInIns = 0, itemLen = 0) => {
      const oldText = src.slice(start, end);
      if (newNodes) {
        next.push({
          start: start + delta + itemOffsetInIns,
          end: start + delta + itemOffsetInIns + itemLen,
          kind: newNodes.length === 1 ? newNodes[0].type.name : 'mixed',
          opts: emitOpts,
          nodes: newNodes,
          raw: false,
        });
      }
      if (oldText !== ins) {
        let p = 0;
        const max = Math.min(oldText.length, ins.length);
        while (p < max && oldText.charCodeAt(p) === ins.charCodeAt(p)) p++;
        // Never split a surrogate pair or a CRLF.
        while (p > 0 && (mdwIsLow(oldText.charCodeAt(p)) || (oldText.charCodeAt(p) === 10 && oldText.charCodeAt(p - 1) === 13))) p--;
        let s = 0;
        while (s < max - p && oldText.charCodeAt(oldText.length - 1 - s) === ins.charCodeAt(ins.length - 1 - s)) s++;
        while (s > 0 && (mdwIsLow(oldText.charCodeAt(oldText.length - s)) || (oldText.charCodeAt(oldText.length - s) === 10 && oldText.charCodeAt(oldText.length - s - 1) === 13))) s--;
        edits.push({ start: start + p, end: end - s, oldText: oldText.slice(p, oldText.length - s), text: ins.slice(p, ins.length - s) });
      }
      delta += ins.length - oldText.length;
    };
    for (const a of [...anchors, null]) {
      const oldFrom = prev ? prev.ii + 1 : 0;
      const oldTo = a ? a.ii : model.items.length;
      const newFrom = prev ? prev.to : 0;
      const newTo = a ? a.from : cur.length;
      if (oldTo > oldFrom || newTo > newFrom) {
        let nodes = cur.slice(newFrom, newTo);
        // A lone empty paragraph at the very end (a ProseMirror artefact) is not text.
        if (!a && nodes.length && nodes[nodes.length - 1].type.name === 'paragraph' && nodes[nodes.length - 1].content.size === 0) nodes = nodes.slice(0, -1);
        // A re-serialized region keeps the style of the block it replaces (or of the block before it).
        emitOpts = oldTo > oldFrom ? model.items[oldFrom].opts : prev ? model.items[prev.ii].opts : undefined;
        let text = nodes.length ? mdwSerializeNodes(mw, ctx, nodes, emitOpts) : '';
        if (oldTo - oldFrom === 1 && nodes.length === 1 && nodes[0].type.name === 'table') {
          text = mdwKeepTableDelimiters(text, src.slice(model.items[oldFrom].start, model.items[oldFrom].end).replace(/\r\n?/g, '\n'));
        }
        if (oldTo - oldFrom === 1 && nodes.length === 1 && nodes[0].type.name === 'heading' && emitOpts && emitOpts.setext) {
          text = mdwKeepSetextUnderline(text, src.slice(model.items[oldFrom].start, model.items[oldFrom].end).replace(/\r\n?/g, '\n'));
        }
        text = text.replace(/\n/g, eol);
        if (oldTo > oldFrom) {
          let start = model.items[oldFrom].start;
          let end = model.items[oldTo - 1].end;
          if (!nodes.length) {
            if (prev) start = model.items[prev.ii].end;
            else if (a) end = model.items[a.ii].start;
            emit(start, end, '', null);
          } else {
            // Never let a changed block merge with a neighbour that follows / precedes it without a blank line.
            const lazy = (/** @type {MdwItem | undefined} */ it) => !!it && /^(paragraph|blockquote|bullet_list|ordered_list|gap)$/.test(it.kind || '');
            const blank = /\r?\n[ \t]*\r?\n/;
            // (0.2.1, B7) The author's separator stays: a blank line is added only where the blocks could merge. An ATX heading
            // and a fenced code block start a new block even right after a paragraph line, so none is added next to them.
            const head =
              prev && !blank.test(src.slice(model.items[prev.ii].end, start)) && (nodes[0].type.name === 'paragraph' || lazy(model.items[prev.ii])) && !mdwStartsBlockNode(nodes[0], emitOpts)
                ? eol
                : '';
            const tail =
              a &&
              !blank.test(src.slice(end, model.items[a.ii].start)) &&
              nodes[nodes.length - 1].type.name === 'paragraph' &&
              !mdwStartsBlockText(src.slice(model.items[a.ii].start, model.items[a.ii].end))
                ? eol
                : '';
            emit(start, end, head + text + tail, nodes, head.length, text.length);
          }
        } else if (nodes.length) {
          if (prev) {
            const at = model.items[prev.ii].end;
            // A blank line on BOTH sides, so the new block never merges with its neighbours.
            const after = a ? src.slice(at, model.items[a.ii].start) : '';
            const needTail = a && !/\r?\n[ \t]*\r?\n/.test(after);
            emit(at, at, sep + text + (needTail ? eol : ''), nodes, sep.length, text.length);
          } else if (a) {
            const at = model.items[a.ii].start;
            emit(at, at, text + sep, nodes, 0, text.length);
          } else emit(0, src.length, text, nodes, 0, text.length);
        }
      }
      if (a) {
        const it = model.items[a.ii];
        next.push({ ...it, nodes: cur.slice(a.from, a.to), start: it.start + delta, end: it.end + delta });
      }
      prev = a;
    }
    const source = mdwApplyEdits(src, edits);
    next.sort((x, y) => x.start - y.start);
    return { edits, next: { source, eol, items: next } };
  });
}

/**
 * @param {string} source
 * @param {MdTextEdit[]} edits
 */
function mdwApplyEdits(source, edits) {
  let out = source;
  for (const e of [...edits].sort((a, b) => b.start - a.start)) {
    if (out.slice(e.start, e.end) !== e.oldText) throw new Error(`oldText mismatch at ${e.start}`);
    out = out.slice(0, e.start) + e.text + out.slice(e.end);
  }
  return out;
}

/**
 * (0.2.1, B3) Edits made on `oldSource`, moved onto `newSource` (the file after a change that came from elsewhere, for example
 * an undo). Only when every edit lies clearly before or clearly after the one region where the two texts differ (not
 * touching it) and its old text is found at the moved place; otherwise null (the caller drops the typing and says so).
 * @param {string} oldSource
 * @param {string} newSource
 * @param {MdTextEdit[]} edits
 * @returns {MdTextEdit[] | null}
 */
function mdwRebaseEdits(oldSource, newSource, edits) {
  if (!edits.length) return null; // nothing to move (the host refuses an empty list)
  const max = Math.min(oldSource.length, newSource.length);
  let p = 0;
  while (p < max && oldSource.charCodeAt(p) === newSource.charCodeAt(p)) p++;
  while (p > 0 && (mdwIsLow(oldSource.charCodeAt(p)) || (oldSource.charCodeAt(p) === 10 && oldSource.charCodeAt(p - 1) === 13))) p--;
  let s = 0;
  while (s < max - p && oldSource.charCodeAt(oldSource.length - 1 - s) === newSource.charCodeAt(newSource.length - 1 - s)) s++;
  while (s > 0 && (mdwIsLow(oldSource.charCodeAt(oldSource.length - s)) || (oldSource.charCodeAt(oldSource.length - s) === 10 && oldSource.charCodeAt(oldSource.length - s - 1) === 13))) s--;
  const regionEnd = oldSource.length - s;
  const delta = newSource.length - oldSource.length;
  /** @type {MdTextEdit[]} */
  const out = [];
  for (const e of edits) {
    /** @type {MdTextEdit} */
    let moved;
    if (e.end < p) moved = e;
    else if (e.start > regionEnd) moved = { ...e, start: e.start + delta, end: e.end + delta };
    else return null;
    if (moved.start < 0 || newSource.slice(moved.start, moved.end) !== moved.oldText) return null;
    out.push(moved);
  }
  return out;
}

/**
 * Offset of the start of 0-based source `line` (a line break is \n, \r\n or a lone \r).
 * @param {string} source
 * @param {number} line
 */
function mdwOffsetOfLine(source, line) {
  let offset = 0;
  for (let l = 0; l < line && offset < source.length; l++) {
    const lf = source.indexOf('\n', offset);
    const cr = source.indexOf('\r', offset);
    let end = lf < 0 ? cr : cr < 0 ? lf : Math.min(lf, cr);
    if (end < 0) return source.length;
    end += source.charCodeAt(end) === 13 && source.charCodeAt(end + 1) === 10 ? 2 : 1;
    offset = end;
  }
  return offset;
}

/**
 * 0-based source line of an offset.
 * @param {string} source
 * @param {number} offset
 */
function mdwLineOfOffset(source, offset) {
  let line = 0;
  const end = Math.min(offset, source.length);
  for (let i = 0; i < end; i++) {
    const c = source.charCodeAt(i);
    if (c === 13) {
      if (source.charCodeAt(i + 1) === 10) i++;
      line++;
    } else if (c === 10) line++;
  }
  return line;
}

// ----- MARKDOWN: WYSIWYG EDITOR -----
// The WYSIWYG editor is Milkdown Crepe 7.22.3 with the minimal feature set only (list item, link tooltip, toolbar,
// table, cursor, block edit, placeholder): no CodeMirror, LaTeX, image block, top bar or AI (D-037). Everything is
// loaded lazily (dist/chunks/), only when WYSIWYG opens. `remark-stringify` / `remark-gfm` come from the same module
// graph as Milkdown, so the editor can find their serializer attachers by object identity (contract §9.3).

/**
 * @typedef {object} MdwModules
 * @property {typeof import('@milkdown/crepe/builder')} builder
 * @property {typeof import('@milkdown/crepe/feature/list-item')} listItem
 * @property {typeof import('@milkdown/crepe/feature/link-tooltip')} linkTooltip
 * @property {typeof import('@milkdown/crepe/feature/toolbar')} toolbar
 * @property {typeof import('@milkdown/crepe/feature/table')} table
 * @property {typeof import('@milkdown/crepe/feature/cursor')} cursor
 * @property {typeof import('@milkdown/crepe/feature/block-edit')} blockEdit
 * @property {typeof import('@milkdown/crepe/feature/placeholder')} placeholder
 * @property {typeof import('@milkdown/kit/core')} core
 * @property {typeof import('@milkdown/kit/transformer')} transformer
 * @property {typeof import('@milkdown/kit/utils')} utils
 * @property {typeof import('@milkdown/kit/prose/state')} proseState
 * @property {typeof import('@milkdown/kit/plugin/history')} history
 * @property {typeof import('@milkdown/kit/plugin/trailing')} trailing
 * @property {typeof import('@milkdown/kit/preset/commonmark')} commonmark
 * @property {typeof import('@milkdown/kit/plugin/upload')} upload
 * @property {typeof import('remark-stringify')} remarkStringify
 * @property {typeof import('remark-gfm')} remarkGfm
 */

/** @type {Promise<MdwModules> | null} */
let mdwLoading = null;

/**
 * Loads the WYSIWYG editor modules (one lazy load per page; a failed load can be retried).
 * @returns {Promise<MdwModules>}
 */
function mdwLoad() {
  if (!mdwLoading) {
    mdwLoading = Promise.all([
      import('@milkdown/crepe/builder'),
      import('@milkdown/crepe/feature/list-item'),
      import('@milkdown/crepe/feature/link-tooltip'),
      import('@milkdown/crepe/feature/toolbar'),
      import('@milkdown/crepe/feature/table'),
      import('@milkdown/crepe/feature/cursor'),
      import('@milkdown/crepe/feature/block-edit'),
      import('@milkdown/crepe/feature/placeholder'),
      import('@milkdown/kit/core'),
      import('@milkdown/kit/transformer'),
      import('@milkdown/kit/utils'),
      import('@milkdown/kit/prose/state'),
      import('@milkdown/kit/plugin/history'),
      import('@milkdown/kit/plugin/trailing'),
      import('@milkdown/kit/plugin/upload'),
      import('remark-stringify'),
      import('remark-gfm'),
      import('@milkdown/kit/preset/commonmark'),
    ]).then(
      ([builder, listItem, linkTooltip, toolbar, table, cursor, blockEdit, placeholder, core, transformer, utils,
        proseState, history, trailing, upload, remarkStringify, remarkGfm, commonmark]) => ({
        builder, listItem, linkTooltip, toolbar, table, cursor, blockEdit, placeholder, core, transformer, utils,
        proseState, history, trailing, upload, remarkStringify, remarkGfm, commonmark,
      }),
      (err) => {
        mdwLoading = null; // allow a retry
        throw err;
      },
    );
  }
  return mdwLoading;
}

// ----- WYSIWYG state and flow -----
// (contract §9.3, §9.5) The editor is created on first use and kept while the view lives. Typing is flushed to the host
// 400 ms after the last change (at once on Enter, blur, a mode switch, `pagehide`, `visibilitychange`, `flushRequest` and
// the key commands; never during IME composition); one edit is in flight at a time and the next one is computed from the
// editor again when it is answered. The editor never keeps an undo history: Ctrl/Cmd+Z, Ctrl+Y, Ctrl/Cmd+Shift+Z and
// Ctrl/Cmd+S flush, then ask the host (`command`) to run VS Code's undo / redo / save after the queued edit.

const MD_WYSIWYG_FLUSH_MS = 400;
/** (0.2.1, B2) Building a big document runs in steps of about this long, so the page stays alive and shows its progress. */
const MD_WYSIWYG_STEP_MS = 40;
/** The first step puts this many nodes into the editor (then the size follows the time of the last step). */
const MD_WYSIWYG_STEP_NODES = 60;
/**
 * (0.2.1, B2) Above this weight of the document (see markdownWeight in the host; a paragraph is 1, a table row about 1.5) the editor
 * is made lighter: the browser's own caret instead of the editor's virtual cursor (it measures the layout of the whole page
 * after every key) and no heading-id pass over the whole document on every key. Typing stays fast; only the drop line of a
 * dragged block and the caret between blocks (gap cursor) are given up.
 */
const MD_WYSIWYG_LITE_WEIGHT = 1500;
/** (0.2.1, B2) The lite editor draws this many more blocks per idle step after the load (about 20-30 ms of style + layout). */
const MD_LITE_DRAW_STEP = 60;
const MD_LITE_DRAW_TIMEOUT_MS = 200;
/** The table block selects a clicked cell one animation frame (or 20 ms) after the click: a node selection this soon is that one. */
const MD_CELL_CLICK_MS = 500;
/** An edit the host does not answer within this time is given up (the editor is reloaded from the source). */
const MD_WYSIWYG_ANSWER_MS = 15_000;
const MD_WYSIWYG_LOAD_FAILED = 'Edit mode could not be loaded.';
const MD_WYSIWYG_CHANGED = 'Edit mode cannot open this file without changing it. Use Text edit.';
const MD_WYSIWYG_FILE_CHANGED = 'The file changed; your last change was not applied.';
const MD_WYSIWYG_IMAGE_REFUSED = 'Pasting files is not supported here; add the image as a Markdown link.';

const mdw = {
  /** @type {MdwModules | null} */
  mw: null,
  /** @type {any} */
  editor: null,
  /** @type {HTMLElement | null} */
  holder: null,
  /** @type {MdwModel | null} */
  model: null,
  /** The editor shows the current document and may be typed in (or is read-only on purpose). */
  ready: false,
  /** Why the editor could not open (shown in the status line). */
  failure: '',
  readonly: true,
  /** The document version the model was made from / last accepted edit. */
  version: 0,
  nextEditId: 0,
  /** `next` is null for typing moved onto a newer source (B3): the host's update then reloads the editor. @type {{ editId: number, next: MdwModel | null, timer: number } | null} */
  inflight: null,
  /** @type {(() => void)[]} */
  waiters: [],
  /** @type {MdMessage | null} */
  deferred: null,
  timer: 0,
  composing: false,
  flushSoon: false,
  /** Bumped by every enter / leave: an async step of an older one stops. */
  session: 0,
  /** The document is being replaced by mdwLoadModel (not a change by the user). */
  loading: false,
  /** (0.2.1, B3) A moved edit was accepted: the host's update (this version or newer) has not arrived, so the model is behind the file. No edit is sent meanwhile. */
  awaitVersion: 0,
  awaitTimer: 0,
  /** (0.2.1) The session whose stepped load is running (an update during it must not restart it). */
  loadingSession: 0,
  /** (0.2.1, B2) The status text while a big document is built ("Loading Edit mode… 40%"). */
  progress: '',
  /** The editor was made without the cursor feature and the heading-id pass (big document). */
  lite: false,
  /** (0.2.1, B2) The lite editor's draw steps (mdwPlugins, liteDraw): `reset` before a load, `start` when it is shown. @type {{ reset: () => void, start: () => void } | null} */
  draw: null,
};

/**
 * Starts the editor for the current mode (called when the mode becomes WYSIWYG and when the view is shown in it).
 * Loads the lazy chunk, creates the editor once, builds the document from the host's blocks and runs the self-check.
 */
async function mdwEnter() {
  const frame = mdFrame;
  if (!frame) return;
  const session = ++mdw.session;
  mdw.failure = '';
  mdw.progress = '';
  mdw.ready = false;
  mdwEndAwait();
  mdShowStatus();
  /** @type {MdwModules} */
  let mw;
  try {
    mw = await mdwLoad();
  } catch (err) {
    if (session !== mdw.session || mdx.reloading) return;
    // VS Code can deliver a broken program file once, and a page keeps a broken module: only a new page can load it again.
    if (!mdx.reloaded) {
      mdx.reloading = true;
      log('warn', `Could not load the Edit mode editor, loading the page again: ${mdErrorMessage(err)}`);
      post(mdx.startLine === null ? { type: 'reloadPage' } : { type: 'reloadPage', line: mdx.startLine });
      return;
    }
    mdx.reloaded = false; // choosing Edit again loads the page again
    logError('Could not load the Edit mode editor', err);
    mdFallbackToPreview(MD_WYSIWYG_LOAD_FAILED);
    return;
  }
  if (session !== mdw.session || mdState.mode !== 'wysiwyg' || mdFrame !== frame) return;
  mdw.mw = mw;
  // The blocks arrive with the host's answer to `setMode` (or with the init): until then the preview stays.
  if (!mdx.blocks) return;
  try {
    if (!mdw.editor) await mdwCreate(mw, frame, session);
    if (session !== mdw.session || mdState.mode !== 'wysiwyg') return;
    const loadedSource = mdState.source;
    mdw.draw?.reset();
    mdw.loadingSession = session;
    let loaded;
    try {
      loaded = await mdwLoadSourceSteps(loadedSource, mdx.blocks, mdx.eol, session);
    } finally {
      if (mdw.loadingSession === session) mdw.loadingSession = 0;
    }
    if (loaded === null) return; // left or replaced while it was built
    const announce = mdw.progress !== '';
    mdw.progress = '';
    // (0.2.1) The file changed while the editor was being built (updates do not restart a running load): load once more.
    if (loaded && mdState.source !== loadedSource) {
      void mdwEnter();
      return;
    }
    if (!loaded) {
      mdFallbackToPreview(MD_WYSIWYG_CHANGED);
      return;
    }
    mdw.version = mdState.version;
    mdw.ready = true;
    mdwShow(true);
    if (!(/** @type {any} */ (globalThis).__fsTestHooks?.mdwHoldDraw)) mdw.draw?.start();
    mdwApplyReadonly();
    if (announce && !mdx.flash) mdFlash('Edit mode is ready.', true); // the live region only said "Loading" before
    mdFrameRefresh();
    // (0.2.2) The way back from Text edit: the editor starts at the text editor's line (once).
    const startLine = mdx.startLine;
    mdx.startLine = null;
    if (startLine !== null) {
      mdwScrollToLine(startLine);
      mdwCaretToLine(startLine);
    }
    mdTocCurrentSoon();
  } catch (err) {
    logError('Could not open the Edit mode editor', err);
    mdw.failure = MD_WYSIWYG_LOAD_FAILED;
    mdFallbackToPreview(MD_WYSIWYG_LOAD_FAILED);
  }
}

/**
 * Creates the Crepe editor (minimal feature set, no history / trailing / upload) in the frame's holder.
 * @param {MdwModules} mw
 * @param {MdFrame} frame
 * @param {number} session
 */
async function mdwCreate(mw, frame, session) {
  const { CrepeBuilder } = mw.builder;
  const holder = h('div', { class: 'md-wysiwyg-editor' });
  frame.wysiwyg.replaceChildren(holder);
  const builder = new CrepeBuilder({ root: holder, defaultValue: '' });
  builder
    .addFeature(mw.listItem.listItem)
    .addFeature(mw.linkTooltip.linkTooltip)
    .addFeature(mw.toolbar.toolbar)
    .addFeature(mw.table.table)
    .addFeature(mw.blockEdit.blockEdit)
    .addFeature(mw.placeholder.placeholder);
  // (0.2.1, B2) A heavy document gets the lighter editor (see MD_WYSIWYG_LITE_WEIGHT): no virtual cursor, no heading-id pass.
  const lite = (mdx.limits?.weight ?? 0) > MD_WYSIWYG_LITE_WEIGHT;
  // The lite editor keeps the gap cursor and the drop indicator (keyboard access before / after a block at the edge); only the
  // virtual cursor (the costly layout read per key) is off.
  builder.addFeature(mw.cursor.cursor, lite ? { virtual: false } : undefined);
  mdw.lite = lite;
  // The page lays out and paints only the blocks near the view (viewer.css): shown at once, all blocks took 1-2 s in one task.
  holder.classList.toggle('md-wysiwyg-lite', lite);
  const editor = builder.editor;
  for (const plugin of mdwPlugins(mw, {
    onChange: mdwOnChange,
    onRefuse: (text) => mdFlash(text),
    resolveImage: mdwResolveImage,
  })) {
    editor.use(plugin);
  }
  // No undo history of its own and no trailing paragraph: the document's undo is VS Code's, and the file never gets a
  // line the user did not type. Nothing is uploaded: a dropped or pasted file is refused (mdwPlugins).
  await editor.remove(mw.history.history);
  await editor.remove(mw.trailing.trailing);
  if (lite) await editor.remove(mw.commonmark.syncHeadingIdPlugin);
  editor.config((/** @type {any} */ ctx) =>
    ctx.update(mw.upload.uploadConfig.key, (/** @type {any} */ p) => ({
      ...p,
      uploader: async () => {
        mdFlash(MD_WYSIWYG_IMAGE_REFUSED);
        return [];
      },
    })),
  );
  await builder.create();
  if (session !== mdw.session || !mdFrame) {
    void builder.destroy();
    return;
  }
  if (!mdwCheckIdentity(editor, mw)) {
    void builder.destroy();
    throw new Error('the editor does not use the remark modules of this script');
  }
  mdw.editor = builder;
  mdw.holder = holder;
  // Test seam: a test page defines `globalThis.__fsTestHooks = {}` before this script runs; the editor then registers
  // itself there (the webview tests drive ProseMirror transactions through it). Without it nothing is exposed.
  const testHooks = /** @type {any} */ (globalThis).__fsTestHooks;
  if (testHooks && typeof testHooks === 'object') {
    testHooks.mdw = { mw, editor: builder.editor, state: mdw, rebase: mdwRebaseEdits, computeEdits: () => mdwComputeEdits(builder.editor, mw, /** @type {MdwModel} */ (mdw.model)) };
  }
  // Keys, composition, links and focus: on the holder, in the capture phase where VS Code must not see the key.
  listen(holder, 'keydown', mdwOnKeyDown, true);
  listen(holder, 'keydown', mdwOnEscape, true);
  listen(holder, 'beforeinput', mdwOnBeforeInput, true);
  listen(holder, 'compositionstart', () => (mdw.composing = true), true);
  listen(holder, 'compositionend', () => {
    mdw.composing = false;
    mdwSchedule();
  }, true);
  listen(holder, 'click', mdwOnClick, true);
  listen(holder, 'auxclick', mdwOnClick, true);
  listen(holder, 'focusout', () => void mdwFlush(), true);
  mdwKeepCaretOnFocus(holder, builder.editor.action((/** @type {any} */ ctx) => ctx.get(mw.core.editorViewCtx)));
  listen(frame.wysiwyg, 'scroll', mdTocCurrentSoon, { passive: true });
  listen(document, 'visibilitychange', () => {
    if (document.visibilityState === 'hidden') void mdwFlush();
  });
  listen(window, 'pagehide', () => void mdwFlush());
}

/**
 * Makes the editor show `source` (blocks from the host) and runs the load self-check: serializing the document right after
 * the load must give no edit at all, else the file would change without a keystroke.
 * @param {string} source
 * @param {MdSourceBlock[]} blocks
 * @param {string} eol
 * @returns {boolean} false: the editor cannot show this file without changing it
 */
function mdwLoadSource(source, blocks, eol) {
  const mw = mdw.mw;
  const editor = mdw.editor?.editor;
  if (!mw || !editor) return false;
  const view = editor.action((/** @type {any} */ ctx) => ctx.get(mw.core.editorViewCtx));
  const before = view.state.selection.from;
  const model = mdwLoadModel(editor, mw, source, blocks, eol);
  return mdwAcceptLoad(mw, editor, view, model, before);
}

/**
 * (0.2.1, B2) mdwLoadSource in steps with a progress text (the entry of the editor; a reload after an edit stays in one step).
 * @param {string} source
 * @param {MdSourceBlock[]} blocks
 * @param {string} eol
 * @param {number} session the entry this load belongs to
 * @returns {Promise<boolean | null>} null: stopped (the view was left or entered again)
 */
async function mdwLoadSourceSteps(source, blocks, eol, session) {
  const mw = mdw.mw;
  const editor = mdw.editor?.editor;
  if (!mw || !editor) return false;
  const view = editor.action((/** @type {any} */ ctx) => ctx.get(mw.core.editorViewCtx));
  const before = view.state.selection.from;
  let shown = -1;
  const model = await mdwLoadModelSteps(
    editor,
    mw,
    source,
    blocks,
    eol,
    (done, total) => {
      // Announced in steps of 10 %: the status line is a live region.
      // Never 100 %: the blocks are built, but the nodes still go into the editor (a long step); the status ends when it is ready.
      const percent = Math.min(90, Math.floor((done / Math.max(1, total)) * 10) * 10);
      const inserting = done >= total;
      const key = inserting ? -1 : percent;
      if (key === shown) return;
      shown = key;
      mdw.progress = inserting
        ? `Loading Edit mode… ${percent}% (inserting the blocks)`
        : `Loading Edit mode… ${percent}% (${done.toLocaleString('en-US')} of ${total.toLocaleString('en-US')} blocks)`;
      mdShowStatus();
    },
    () => session === mdw.session && mdState.mode === 'wysiwyg' && mdFrame !== null,
  );
  if (!model) return null;
  return mdwAcceptLoad(mw, editor, view, model, before);
}

/**
 * The self-check after a load (no edit may come out of a document that was not touched), then the caret goes back.
 * @param {MdwModules} mw
 * @param {any} editor
 * @param {any} view
 * @param {MdwModel} model
 * @param {number} before the caret before the load
 */
function mdwAcceptLoad(mw, editor, view, model, before) {
  const { edits } = mdwComputeEdits(editor, mw, model);
  if (edits.length) {
    logError(`Edit mode self-check failed: ${edits.length} edit(s) right after the load: ${JSON.stringify(edits[0]).slice(0, 300)}`);
    return false;
  }
  mdw.model = model;
  const size = view.state.doc.content.size;
  try {
    const { TextSelection } = mw.proseState;
    view.dispatch(view.state.tr.setSelection(TextSelection.near(view.state.doc.resolve(Math.min(before, size)))).setMeta('addToHistory', false));
  } catch {
    // the caret goes to the start: no harm
  }
  if (model.stats) log('info', `Edit mode: ${model.stats.editable} editable and ${model.stats.raw} protected blocks of ${model.stats.blocks}`);
  return true;
}

/** @param {string} src the image path as written in the Markdown */
function mdwResolveImage(src) {
  if (!src || MD_SCHEME_RE.test(src) || src.startsWith('//') || src.startsWith('#') || !mdx.resourceBase) return src;
  const path = src.split(/[?#]/)[0];
  if (/^[a-z]:[\\/]/i.test(path) || path.startsWith('/') || path.startsWith('\\')) return src;
  try {
    return new URL(path, new URL(mdx.resourceBase, location.href)).toString();
  } catch {
    return src;
  }
}

// ----- WYSIWYG: typing -> edits -----

/** A change of the editor document (called by the editor plugin for every transaction that changed it). */
function mdwOnChange() {
  if (!mdw.ready || mdw.loading) return;
  if (mdw.flushSoon) {
    mdw.flushSoon = false;
    void mdwFlush();
    return;
  }
  mdwSchedule();
}

function mdwSchedule() {
  window.clearTimeout(mdw.timer);
  mdw.timer = window.setTimeout(() => void mdwFlush(), MD_WYSIWYG_FLUSH_MS);
}

/**
 * Sends the pending typing (as one edit) and waits for the answer; repeats while more typing came in meanwhile (at most a
 * few rounds). Resolves when nothing is pending, the editor is read-only, or the host refused.
 */
async function mdwFlush() {
  window.clearTimeout(mdw.timer);
  for (let round = 0; round < 20; round++) {
    while (mdw.inflight || mdw.awaitVersion) await new Promise((resolve) => mdw.waiters.push(() => resolve(undefined)));
    if (!mdw.ready || mdw.readonly || mdw.composing) return;
    if (!mdwSendPending()) return;
  }
}

/** @returns {boolean} an edit was sent */
function mdwSendPending() {
  const mw = mdw.mw;
  const editor = mdw.editor?.editor;
  const model = mdw.model;
  if (!mw || !editor || !model || mdw.inflight || mdw.awaitVersion) return false;
  let result;
  try {
    result = mdwComputeEdits(editor, mw, model);
  } catch (err) {
    logError('Edit mode could not compute the change', err);
    mdw.readonly = true;
    mdFlash('FileStudio could not save your last change. The editor was reloaded from the file.');
    mdwReloadFromSource();
    return false;
  }
  if (!result.edits.length) return false;
  const editId = ++mdw.nextEditId;
  const timer = window.setTimeout(() => {
    if (mdw.inflight?.editId !== editId) return;
    logError(`Edit mode edit ${editId} was not answered by the host`);
    mdwEditDone(false, 'The host did not answer; the editor was reloaded from the file.');
  }, MD_WYSIWYG_ANSWER_MS);
  mdw.inflight = { editId, next: result.next, timer };
  post({ type: 'edit', editId, baseVersion: mdw.version, intent: { kind: 'mdText', edits: result.edits } });
  return true;
}

/**
 * The host's answer to an `edit` of this view.
 * @param {EditResultMessage} msg
 */
function mdwOnEditResult(msg) {
  if (currentKind() !== 'markdown') return;
  const inflight = mdw.inflight;
  if (!inflight || inflight.editId !== msg.editId) return;
  if (msg.accepted) {
    if (inflight.next) mdw.model = inflight.next;
    else if (mdState.version < msg.version) mdwBeginAwait(msg.version);
    mdw.version = msg.version;
    mdwEditDone(true);
  } else {
    log('info', `Edit mode edit refused (${msg.code}): ${msg.reason}`);
    mdwEditDone(false, msg.reason);
  }
}

/**
 * (0.2.1, B3) After a moved edit the file has the typing but the model does not: until the host's update has reloaded the editor
 * no new edit is built from the model (it would be placed at a shifted offset). If the update never comes, the wait ends.
 * @param {number} version
 */
function mdwBeginAwait(version) {
  mdwEndAwait();
  mdw.awaitVersion = version;
  mdw.awaitTimer = window.setTimeout(() => {
    mdw.awaitTimer = 0;
    mdwEndAwait(true);
  }, MD_WYSIWYG_ANSWER_MS);
}

/** @param {boolean} [timedOut] */
function mdwEndAwait(timedOut) {
  window.clearTimeout(mdw.awaitTimer);
  mdw.awaitTimer = 0;
  if (!mdw.awaitVersion) return;
  mdw.awaitVersion = 0;
  if (timedOut) logError('The host did not send its update after an accepted edit');
  for (const resolve of mdw.waiters.splice(0)) resolve();
}

/**
 * @param {boolean} accepted
 * @param {string} [reason]
 */
function mdwEditDone(accepted, reason) {
  const inflight = mdw.inflight;
  if (inflight) window.clearTimeout(inflight.timer);
  mdw.inflight = null;
  const waiters = mdw.waiters.splice(0);
  if (!accepted) {
    // What the editor shows is not in the file: show the file again (the host sends a fresh rendering for the reasons
    // that need one; this reload covers the others).
    if (reason) mdFlash(reason);
    mdw.deferred = null;
    mdwReloadFromSource();
  } else if (mdw.deferred) {
    const msg = mdw.deferred;
    mdw.deferred = null;
    mdwOnUpdate(msg);
  }
  for (const resolve of waiters) resolve();
}

/** Rebuilds the editor from the latest source and blocks the host sent (they are the file as it is now). */
function mdwReloadFromSource() {
  if (!mdw.ready || !mdx.blocks) return;
  const ok = mdwLoadSource(mdState.source, mdx.blocks, mdx.eol);
  mdw.version = mdState.version;
  if (!ok) mdFallbackToPreview(MD_WYSIWYG_CHANGED);
}

/**
 * `markdownUpdate` of a panel in WYSIWYG mode (blocks, no html): the document changed. Our own accepted edit has the same
 * text as the model: nothing to do. Anything else (another panel, undo, the file changed on disk) reloads the editor;
 * typing that was not sent yet is dropped with a message.
 * @param {MdMessage} msg
 */
function mdwOnUpdate(msg) {
  if (mdw.inflight) {
    mdw.deferred = msg; // after the answer to our edit
    return;
  }
  if (!mdw.ready) {
    // The blocks have just arrived. A load that is running is not restarted (it would start from 0 at every update): when it
    // ends, mdwEnter loads again if the file changed meanwhile.
    if (mdState.mode === 'wysiwyg' && !mdw.loadingSession) void mdwEnter();
    return;
  }
  if (mdw.awaitVersion && mdState.version >= mdw.awaitVersion) {
    try {
      mdwOnUpdateNow();
    } finally {
      mdwEndAwait(); // the waiting flushes go on after the editor shows the new text
    }
    return;
  }
  mdwOnUpdateNow();
}

/** The update of a ready editor (see mdwOnUpdate). */
function mdwOnUpdateNow() {
  // An update that waited for the answer to a later edit: older than the editor. The update of that edit follows.
  if (mdState.version < mdw.version) return;
  const model = mdw.model;
  if (model && model.source === mdState.source) {
    mdw.version = mdState.version;
    mdwApplyReadonly();
    return;
  }
  const mw = mdw.mw;
  const editor = mdw.editor?.editor;
  /** @type {MdTextEdit[]} */
  let pending = [];
  let typed = false;
  try {
    pending = mw && editor && model ? mdwComputeEdits(editor, mw, model).edits : [];
    typed = pending.length > 0;
  } catch {
    typed = true;
  }
  // (0.2.1, B3) Typing made on the old text (for example in the moments after Ctrl+Z, before the undo reached the editor) is
  // moved onto the new text when it does not touch the part that changed; every offset and old text is checked again here
  // and by the host. Otherwise it is dropped, with a message (never written to the wrong place).
  const moved = typed && model && !mdw.readonly && pending.length > 0 ? mdwRebaseEdits(model.source, mdState.source, pending) : null;
  if (typed && !moved) mdFlash(MD_WYSIWYG_FILE_CHANGED);
  window.clearTimeout(mdw.timer);
  mdwReloadFromSource();
  mdwApplyReadonly();
  if (moved && mdw.ready) mdwSendMoved(moved);
}

/**
 * Sends typing that was moved onto the current source (see mdwOnUpdate). The editor shows the current source; when the host
 * accepts, its update brings the text with the typing and the editor is reloaded from it.
 * @param {MdTextEdit[]} edits
 */
function mdwSendMoved(edits) {
  if (mdw.inflight || mdw.readonly) return;
  const editId = ++mdw.nextEditId;
  const timer = window.setTimeout(() => {
    if (mdw.inflight?.editId !== editId) return;
    logError(`Edit mode edit ${editId} was not answered by the host`);
    mdwEditDone(false, 'The host did not answer; the editor was reloaded from the file.');
  }, MD_WYSIWYG_ANSWER_MS);
  mdw.inflight = { editId, next: null, timer };
  post({ type: 'edit', editId, baseVersion: mdw.version, intent: { kind: 'mdText', edits } });
}

/** The edit state changed (settings, read-only, the save check finished): read-only or editable, or back to Preview. */
function mdwOnEditStateChange() {
  if (mdState.mode !== 'wysiwyg') return;
  const availability = mdWysiwygAvailability();
  if (availability.state === 'disabled') {
    void mdwFlush().then(() => mdFallbackToPreview(availability.reason));
    return;
  }
  mdwApplyReadonly();
}

/** The editor is typed in only while the host allows it (`kinds` has `mdText`). */
function mdwApplyReadonly() {
  const mw = mdw.mw;
  const holder = mdw.holder;
  if (!mw || !holder || !mdw.editor) return;
  const readonly = mdWysiwygAvailability().state !== 'ok';
  mdw.readonly = readonly;
  try {
    const view = mdw.editor.editor.action((/** @type {any} */ ctx) => ctx.get(mw.core.editorViewCtx));
    view.setProps({ editable: () => !readonly });
  } catch (err) {
    logError('Could not change the read-only state of the editor', err);
  }
  holder.classList.toggle('md-wysiwyg-readonly', readonly);
  const pm = holder.querySelector('.ProseMirror');
  pm?.setAttribute('aria-readonly', String(readonly));
  pm?.setAttribute('aria-multiline', 'true');
  pm?.setAttribute('aria-label', `${mdState.fileName || 'Markdown'} editor`);
  mdShowStatus();
}

/** The toolbar leaves WYSIWYG: pending typing is sent first. */
async function mdwLeave() {
  mdw.session++;
  await mdwFlush();
  mdw.ready = false;
  mdwShow(false);
}

function mdwDispose() {
  mdw.session++;
  window.clearTimeout(mdw.timer);
  if (mdw.inflight) window.clearTimeout(mdw.inflight.timer);
  mdw.inflight = null;
  for (const resolve of mdw.waiters.splice(0)) resolve();
  mdw.deferred = null;
  mdw.ready = false;
  mdw.model = null;
  mdw.failure = '';
  const builder = mdw.editor;
  mdw.editor = null;
  mdw.holder = null;
  if (builder) {
    try {
      void builder.destroy();
    } catch (err) {
      logError('Could not destroy the Edit mode editor', err);
    }
  }
}

// ----- WYSIWYG: keys, links, flush requests -----

/** @param {KeyboardEvent} e */
function mdwOnKeyDown(e) {
  if (e.isComposing) return;
  const mod = e.ctrlKey || e.metaKey;
  if (!mod || e.altKey) {
    if (e.key === 'Enter') mdw.flushSoon = true;
    return;
  }
  const key = e.key.toLowerCase();
  /** @type {'undo' | 'redo' | 'save' | null} */
  let id = null;
  if (key === 'z') id = e.shiftKey ? 'redo' : 'undo';
  else if (key === 'y' && !e.shiftKey) id = 'redo';
  else if (key === 's' && !e.shiftKey) id = 'save';
  if (!id) return;
  // The editor has no undo history: the key is VS Code's. Flush first, then the host runs it behind the queued edit.
  e.preventDefault();
  e.stopPropagation();
  const command = id;
  void mdwFlush().then(() => post({ type: 'command', id: command }));
}

/**
 * Escape in the text is a way out of the editor: the focus goes to the button of the chosen mode (Tab comes back to the
 * text). Only for a key pressed in the text itself and not yet used: the block menu takes its Escape in a listener on
 * `window` (capture phase, before this one) and marks it as handled, and the boxes of the editor (link, toolbar) are not
 * inside `.ProseMirror`. This runs in the capture phase because ProseMirror marks every Escape as handled itself, so
 * after it nothing can tell a used key from an unused one.
 * @param {KeyboardEvent} e
 */
function mdwOnEscape(e) {
  if (e.key !== 'Escape' || e.defaultPrevented || e.isComposing || e.altKey || e.ctrlKey || e.metaKey || e.shiftKey) return;
  if (!(e.target instanceof Element) || !e.target.closest('.ProseMirror')) return;
  const button = mdFrame?.radios[mdState.mode] ?? mdFrame?.radios.wysiwyg;
  if (!button) return;
  e.preventDefault();
  e.stopPropagation();
  button.focus();
}

/** The browser's own Undo / Redo (context menu, Edit menu) is the same as the keys. @param {InputEvent} e */
function mdwOnBeforeInput(e) {
  if (e.inputType !== 'historyUndo' && e.inputType !== 'historyRedo') return;
  e.preventDefault();
  e.stopPropagation();
  const id = e.inputType === 'historyUndo' ? 'undo' : 'redo';
  void mdwFlush().then(() => post({ type: 'command', id }));
}

/**
 * A plain click in the editor only places the caret (a link is not followed); Ctrl / Cmd + click follows it through the
 * link policy of the host. Never lets the webview navigate. @param {MouseEvent} e
 */
function mdwOnClick(e) {
  const link = e.target instanceof Element ? e.target.closest('a[href]') : null;
  if (!link) return;
  e.preventDefault();
  if (!(e.ctrlKey || e.metaKey) || (e.type === 'auxclick' && e.button !== 1)) return;
  e.stopPropagation();
  const href = (link.getAttribute('href') ?? '').trim();
  if (!href) return;
  if (href.startsWith('#')) {
    let id = href.slice(1);
    try {
      id = decodeURIComponent(id);
    } catch {
      // use the raw text
    }
    const entry = mdState.toc.find((t) => t.slug === id) ?? mdState.toc.find((t) => t.slug.toLowerCase() === id.toLowerCase());
    if (entry) mdwScrollToLine(entry.line);
    return;
  }
  post({ type: 'openLink', href });
}

/**
 * The host asks for the pending typing (Save All, auto save): send it, then say so.
 * @param {number} id
 */
function mdwOnFlushRequest(id) {
  if (currentKind() !== 'markdown') return;
  const answer = () => post({ type: 'flushed', id });
  if (mdState.mode !== 'wysiwyg' || !mdw.ready) {
    answer();
    return;
  }
  void mdwFlush().then(answer, answer);
}

// ----- WYSIWYG: position (TOC, scroll) -----

/** Top-level node positions of the editor document and their DOM nodes (for the TOC and the scroll position). */
function mdwBlockDom() {
  const mw = mdw.mw;
  const builder = mdw.editor;
  if (!mw || !builder) return [];
  const view = builder.editor.action((/** @type {any} */ ctx) => ctx.get(mw.core.editorViewCtx));
  /** @type {{ pos: number, dom: HTMLElement | null }[]} */
  const out = [];
  view.state.doc.forEach((/** @type {any} */ node, /** @type {number} */ offset) => {
    const dom = view.nodeDOM(offset);
    out.push({ pos: offset, dom: dom instanceof HTMLElement ? dom : null });
    void node;
  });
  return out;
}

/** The rows of a table block of the editor (not of the picture that is shown while a row is dragged). @param {Element} dom */
function mdwRows(dom) {
  return Array.from(dom.querySelectorAll('tr')).filter((row) => !row.closest('.drag-preview'));
}

/** The lines of a code block or protected block of the editor. @param {Element} dom @param {number} start its first source line */
function mdwCode(dom, start) {
  const pre = dom.tagName === 'PRE' ? dom : dom.querySelector('pre');
  return pre ? mdCodeLines(pre, pre.classList.contains('fs-raw') ? start : start + 1) : null;
}

/**
 * Where a source line is on the screen (px): the row of a table, the line of a code block, else the start of its block.
 * @param {{ dom: HTMLElement | null, start: number }} block @param {number} line
 */
function mdwLineTop({ dom, start }, line) {
  if (!dom) return 0;
  if (line > start) {
    const rows = mdwRows(dom);
    if (rows.length) return rows[clamp(line - start - 1, 0, rows.length - 1)].getBoundingClientRect().top;
    const code = mdwCode(dom, start);
    if (code && line >= code.first) return code.top(line);
  }
  return dom.getBoundingClientRect().top;
}

/** The first top-level node (position, DOM, first source line) of the source item that holds source line `line`. @param {number} line */
function mdwItemBlock(line) {
  const model = mdw.model;
  if (!model) return null;
  const offset = mdwOffsetOfLine(model.source, line);
  const blocks = mdwBlockDom();
  let index = 0;
  let found = null;
  for (const item of model.items) {
    const block = blocks[index];
    if (block?.dom && item.start <= offset) found = { ...block, item };
    if (item.start > offset) break;
    index += item.nodes.length;
  }
  return found && { pos: found.pos, dom: found.dom, start: mdwLineOfOffset(model.source, found.item.start) };
}

/**
 * (0.2.2) The caret goes to the block of source line `line`, without a scroll: the first focus or arrow key then
 * goes on from the line in view, not from the top of the document. @param {number} line
 */
function mdwCaretToLine(line) {
  const mw = mdw.mw;
  const block = mdwItemBlock(line);
  if (!mw || !mdw.editor || !block) return;
  try {
    const view = mdw.editor.editor.action((/** @type {any} */ ctx) => ctx.get(mw.core.editorViewCtx));
    const { TextSelection } = mw.proseState;
    let pos = block.pos + 1;
    if (block.dom && line > block.start) {
      const rows = mdwRows(block.dom);
      const cell = rows[clamp(line - block.start - 1, 0, rows.length - 1)]?.cells[0];
      const code = rows.length ? null : mdwCode(block.dom, block.start);
      if (cell) pos = view.posAtDOM(cell, 0);
      else if (code && line > code.first) pos += mdwOffsetOfLine(view.state.doc.nodeAt(block.pos)?.textContent ?? '', line - code.first);
    }
    view.dispatch(view.state.tr.setSelection(TextSelection.near(view.state.doc.resolve(pos))).setMeta('addToHistory', false));
    // The first keyboard focus scrolls the caret block to the bottom of the view: put the line back at the top,
    // unless the user moved the caret before (a click keeps the view).
    const selection = view.state.selection;
    view.dom.addEventListener('focus', () => requestAnimationFrame(() => {
      if (view.state.selection.eq(selection)) mdwScrollToLine(line);
    }), { once: true });
  } catch (err) {
    logError('Could not put the caret at the start line', err);
  }
}

/**
 * (0.2.2) The browser puts the caret at the top of the document at a keyboard focus, and ProseMirror moves it back up to
 * 20 ms later: a key in between (a busy page) worked at the top. So the caret goes back in the focus event itself.
 * @param {HTMLElement} holder
 * @param {any} view
 */
function mdwKeepCaretOnFocus(holder, view) {
  let pressed = -Infinity;
  for (const type of ['mousedown', 'mouseup']) listen(holder, type, () => (pressed = performance.now()), true);
  listen(view.dom, 'focus', () => {
    if (performance.now() - pressed < 300) return; // a click (text, block button) sets its own caret
    // Only the browser's own caret (before the first block): a selection someone made in the text stays.
    const sel = window.getSelection();
    if (!sel?.isCollapsed || sel.anchorNode !== view.dom || sel.anchorOffset !== 0) return;
    view.focus();
    view.dispatch(view.state.tr.scrollIntoView()); // the browser scrolled to its caret, not to this one
  });
}

/** Scrolls the editor to a source line (a heading of the table of contents, a row of a table). @param {number} line */
function mdwScrollToLine(line) {
  let block = mdwItemBlock(line);
  const frame = mdFrame;
  if (!block || !frame) return;
  const scroller = frame.wysiwyg;
  const align = () => {
    // The block was drawn again (an edit, a host update): find its new DOM.
    if (block && !block.dom?.isConnected) block = mdwItemBlock(line);
    if (block) scroller.scrollTop += mdwLineTop(block, line) - scroller.getBoundingClientRect().top;
  };
  mdwKeepAligned(scroller, align);
  mdTocCurrentSoon();
}

/**
 * Runs `align` now and in the next frame. The lite editor: the blocks near the new view get their real height a few frames
 * later (viewer.css): keep aligning, until the user scrolls or clicks.
 * @param {HTMLElement} scroller
 * @param {() => void} align
 */
function mdwKeepAligned(scroller, align) {
  align();
  let frames = mdw.lite ? 10 : 0;
  const user = ['wheel', 'keydown', 'pointerdown', 'touchstart'];
  const stop = () => {
    frames = 0;
    for (const type of user) scroller.removeEventListener(type, stop, true);
  };
  if (frames) for (const type of user) scroller.addEventListener(type, stop, { capture: true, passive: true });
  const again = () => {
    if (frames-- <= 0) return stop();
    align();
    requestAnimationFrame(again);
  };
  requestAnimationFrame(again);
}

/**
 * (0.2.2) The reading place of the editor before its font changes. The returned function puts it back: the same row at the
 * top, and the caret in view if it was in view. Null when the editor is not on screen.
 * @returns {(() => void) | null}
 */
function mdwTakePlace() {
  const scroller = mdFrame?.wysiwyg;
  const mw = mdw.mw;
  if (!scroller || scroller.hidden || !mdw.ready || !mdw.editor || !mw) return null;
  const view = mdw.editor.editor.action((/** @type {any} */ ctx) => ctx.get(mw.core.editorViewCtx));
  const box = () => scroller.getBoundingClientRect();
  /** How far the caret is below (+) or above (-) the view. */
  const caretOut = () => {
    const caret = view.coordsAtPos(view.state.selection.head);
    const { top, bottom } = box();
    return Math.max(0, caret.bottom - bottom) || Math.min(0, caret.top - top);
  };
  const seen = caretOut() === 0;
  const block = scroller.scrollTop > 0 ? mdwBlockDom().find(({ dom }) => dom && dom.getBoundingClientRect().bottom > box().top)?.dom : null;
  const row = block ? (block.querySelectorAll(MD_ROWS)[mdRowAt(block, box().top)] ?? block) : null;
  const rect = row?.getBoundingClientRect();
  const offset = rect ? rect.top - box().top : 0;
  return () =>
    mdwKeepAligned(scroller, () => {
      if (row && rect && row.isConnected) {
        const now = row.getBoundingClientRect();
        scroller.scrollTop += now.top - box().top - mdGrownOffset(offset, rect.height, now.height);
      }
      const out = seen ? caretOut() : 0;
      if (out) scroller.scrollTop += out + Math.sign(out) * 8;
    });
}

/** The source line at the top of the editor: of the table row or code line there, else of the block. */
function mdwLineAtTop() {
  const model = mdw.model;
  const frame = mdFrame;
  if (!model || !frame) return 0;
  const blocks = mdwBlockDom();
  const top = frame.wysiwyg.getBoundingClientRect().top;
  let lo = 0;
  let hi = blocks.length;
  while (lo < hi) {
    const mid = (lo + hi) >> 1;
    const dom = blocks[mid].dom;
    if (dom && dom.getBoundingClientRect().bottom <= top + 1 + MD_TOC_TOP_SLACK) lo = mid + 1;
    else hi = mid;
  }
  const nodeIndex = Math.min(lo, blocks.length - 1);
  let index = 0;
  for (const item of model.items) {
    if (nodeIndex < index + item.nodes.length) {
      const start = mdwLineOfOffset(model.source, item.start);
      const dom = nodeIndex === index ? blocks[nodeIndex].dom : null;
      if (!dom || dom.getBoundingClientRect().top > top) return start;
      const rows = mdwRows(dom);
      const row = rows.filter((el) => el.getBoundingClientRect().top <= top + 1).length - 1;
      if (rows.length) return row > 0 ? start + 1 + row : start;
      return Math.floor(mdwCode(dom, start)?.line(top + 1) ?? start);
    }
    index += item.nodes.length;
  }
  return 0;
}

// ===== DOCX =====
// Read-only .docx preview: mammoth HTML (sanitized) on a centered, page-like sheet; conversion warnings collapsed
// above it; links routed like the markdown preview (`#bookmark` in-page, everything else -> openLink); form fields
// (check boxes) show their state but are disabled.

/**
 * Word stores hyperlinks to local files as `file:///C:\dir\Other.docx` (or relative paths). DOMPurify's default URI
 * policy drops `file:` hrefs, which left such links as dead text; here they are kept (DOMPurify's default list plus
 * `file:`) so a click reaches the host's openLink, which applies the same checks as for Markdown links. Nothing is
 * loaded from them: the page never navigates and the CSP allows no file: images.
 */
const DOCX_SANITIZE_OPTIONS = {
  ...MD_SANITIZE_OPTIONS,
  // Also drive-letter paths (`C:\dir\file`, `C:/dir/file`: Word stores these as they were typed), which DOMPurify would
  // read as an unknown `c:` scheme; the host opens them like file: links.
  ALLOWED_URI_REGEXP: /^(?:(?:(?:f|ht)tps?|mailto|tel|callto|sms|cid|xmpp|matrix|file):|[a-z]:[\\/]|[^a-z]|[a-z+.-]+(?:[^a-z+.\-:]|$))/i,
};
/** Text blocks that get their own direction (docxSetDirections; the CSS keeps their tabs and spaces). */
const DOCX_TEXT_BLOCKS = 'p, li, td, th, h1, h2, h3, h4, h5, h6, dt, dd, caption';
/** A letter of a right-to-left script. */
const DOCX_RTL_LETTER = '(?=\\p{L})[\\p{Script=Hebrew}\\p{Script=Arabic}\\p{Script=Syriac}\\p{Script=Thaana}\\p{Script=Nko}\\p{Script=Samaritan}\\p{Script=Mandaic}\\p{Script=Adlam}\\p{Script=Hanifi_Rohingya}]';
const DOCX_RTL_LETTER_RE = new RegExp(DOCX_RTL_LETTER, 'u');
const DOCX_RTL_LETTERS_RE = new RegExp(DOCX_RTL_LETTER, 'gu');
const DOCX_LETTERS_RE = /\p{L}/gu;
/** Words that may push a table past the page (shorter ones are not measured, see docxFitTables). */
const DOCX_LONG_WORD_RE = /\S{8,}/g;

const docxState = {
  /** @type {HTMLElement | null} */
  view: null,
  /** @type {HTMLElement | null} */
  page: null,
  /** @type {MdScrollKeeper} */
  scroll: { anchor: null, offset: 0, top: null, until: 0 },
};

/**
 * `init` for kind 'docx'.
 * @param {{ type?: string, kind?: string, fileName?: string, html: string, warnings?: string[] }} msg
 */
function showDocx(msg) {
  try {
    const page = h('article', { class: 'docx-page' });
    page.innerHTML = sanitize(typeof msg.html === 'string' ? msg.html : '', DOCX_SANITIZE_OPTIONS);
    // Read-only document: form fields (Word check boxes, mammoth renders them as <input type=checkbox>) show their
    // state but cannot be changed — like GitHub's task lists in a view the reader cannot edit.
    page.querySelectorAll('input, select, textarea, button').forEach((el) => {
      /** @type {HTMLInputElement} */ (el).disabled = true;
    });
    // .doc-empty: the note of docx.ts for a file without content.
    if (page.matches(':has(> .doc-empty:only-child)') || (page.childElementCount === 0 && !(page.textContent || '').trim())) {
      page.className = 'docx-empty';
      page.replaceChildren(buildEmpty('This document is empty', 'It has no text, table or picture to show.'));
    }
    const view = h(
      'div',
      {
        class: 'docx-view',
        tabindex: '-1',
        role: 'document',
        'aria-label': msg.fileName || null,
        onclick: docxOnClick,
        onauxclick: docxOnClick,
        onsubmit: mdPreventDefault,
      },
      h('div', { class: 'docx-stack' }, docxBuildWarnings(msg.warnings), page),
    );

    docxState.view = view;
    docxState.page = page;
    docxState.scroll = mdCreateScrollKeeper(view, () => setStateKey(DOCX_STATE_SCROLL_KEY, Math.round(view.scrollTop)));
    onDispose(() => {
      docxState.view = null;
      docxState.page = null;
    });
    docxSetDirections(page);
    root.replaceChildren(view);
    docxWatchTables(page);
    mdHoldOnResize(view, page, docxState.scroll);

    const saved = docxReadScrollTop();
    // images (data: URIs) decode late: hold the offset until the user scrolls
    if (saved !== undefined) mdKeepScroll(view, docxState.scroll, null, 0, saved);
    keepScrollerFocus(view);
    view.focus({ preventScroll: true });
  } catch (err) {
    mdFail(err, 'Could not display the Word document.', false);
  }
}

/**
 * Pixel scroll offset persisted by a previous docx view (vscode.getState), if any.
 * @returns {number | undefined}
 */
function docxReadScrollTop() {
  try {
    const value = getStateKey(DOCX_STATE_SCROLL_KEY);
    return typeof value === 'number' && Number.isFinite(value) && value >= 0 ? value : undefined;
  } catch {
    return undefined;
  }
}

/**
 * Paragraph direction. Word takes it from the paragraph's own right-to-left flag (w:bidi), which mammoth drops, and
 * never from the first letter (unicode-bidi: plaintext would right-align an English paragraph that starts with a Hebrew
 * name). The closest guess: a text block is right-to-left when most of its letters are of a right-to-left script (a tie
 * goes to its first letter); a block without letters keeps the direction of the block around it.
 * @param {HTMLElement} page
 */
function docxSetDirections(page) {
  if (!DOCX_RTL_LETTER_RE.test(page.textContent || '')) return; // everything left-to-right, as the page is
  /** @type {Map<Element, string>} */
  const dirs = new Map();
  page.querySelectorAll(DOCX_TEXT_BLOCKS).forEach((el) => {
    const outer = el.parentElement && el.parentElement.closest(DOCX_TEXT_BLOCKS);
    const inherited = (outer && dirs.get(outer)) || 'ltr';
    const own = docxTextDirection(el.textContent || '') || inherited;
    dirs.set(el, own);
    if (own !== inherited) /** @type {HTMLElement} */ (el).dir = own;
  });
}

/**
 * @param {string} text
 * @returns {'ltr' | 'rtl' | null} null when the text has no letters
 */
function docxTextDirection(text) {
  const letters = (text.match(DOCX_LETTERS_RE) || []).length;
  if (!letters) return null;
  const rtl = (text.match(DOCX_RTL_LETTERS_RE) || []).length;
  if (rtl * 2 !== letters) return rtl * 2 > letters ? 'rtl' : 'ltr';
  const first = /\p{L}/u.exec(text);
  return first && DOCX_RTL_LETTER_RE.test(first[0]) ? 'rtl' : 'ltr';
}

/**
 * Keeps tables on the page (docxFitTables) now and whenever the page width changes (window, editor split).
 * @param {HTMLElement} page
 */
function docxWatchTables(page) {
  if (!page.querySelector('table')) return;
  let width = -1;
  const observer = new ResizeObserver(() => {
    if (page.clientWidth === width) return;
    width = page.clientWidth;
    docxFitTables(page);
  });
  observer.observe(page);
  onDispose(() => observer.disconnect());
}

/**
 * Like Word, a word too long for the page (a URL, a path) wraps inside its cell instead of pushing the table past the
 * page. Only where needed: in a table wider than the page, the cells with the longest words may break them anywhere
 * (class docx-cell-wrap), longest first, until the table fits. overflow-wrap: anywhere on every cell would let the
 * table layout squeeze the other columns below their own words ('Qua/ntit/y', '14,2/50.0/0').
 * @param {HTMLElement} page
 */
function docxFitTables(page) {
  const style = getComputedStyle(page);
  const available = page.clientWidth - parseFloat(style.paddingLeft) - parseFloat(style.paddingRight) + 0.5;
  const range = document.createRange();
  page.querySelectorAll('table').forEach((table) => {
    if (table.parentElement && table.parentElement.closest('table')) return; // nested: fitted with its outer table
    if (table.getBoundingClientRect().width <= available) return;
    /** @type {{ cell: Element, widest: number }[]} */
    const cells = [];
    table.querySelectorAll('td, th').forEach((cell) => {
      if (cell.classList.contains('docx-cell-wrap')) return;
      let widest = 0;
      const walker = document.createTreeWalker(cell, NodeFilter.SHOW_TEXT);
      for (let node = walker.nextNode(); node; node = walker.nextNode()) {
        for (const match of (node.nodeValue || '').matchAll(DOCX_LONG_WORD_RE)) {
          range.setStart(node, match.index);
          range.setEnd(node, match.index + match[0].length);
          widest = Math.max(widest, range.getBoundingClientRect().width);
        }
      }
      if (widest > 0) cells.push({ cell, widest });
    });
    cells.sort((a, b) => b.widest - a.widest);
    // A batch of similar widths per layout pass: few passes even for a column full of long links.
    let next = 0;
    while (next < cells.length && table.getBoundingClientRect().width > available) {
      const limit = cells[next].widest * 0.75;
      while (next < cells.length && cells[next].widest >= limit) cells[next++].cell.classList.add('docx-cell-wrap');
    }
    // Still too wide (many columns of short words): every cell wraps, as Word does in columns narrower than a word.
    if (table.getBoundingClientRect().width > available) {
      table.querySelectorAll('td, th').forEach((cell) => cell.classList.add('docx-cell-wrap'));
    }
  });
}

/**
 * @param {MouseEvent} event
 */
function docxOnClick(event) {
  if (event.type === 'auxclick' && event.button !== 1) return;
  const target = event.target instanceof Element ? event.target : null;
  const link = target && target.closest(MD_LINK_SELECTOR);
  const page = docxState.page;
  if (link && page && page.contains(link)) mdRouteLink(event, link, page, null, docxState.scroll);
}

/**
 * Collapsible list of mammoth warnings, identical messages grouped with a count.
 * @param {unknown} warnings
 * @returns {HTMLElement | null}
 */
function docxBuildWarnings(warnings) {
  if (!Array.isArray(warnings) || warnings.length === 0) return null;
  /** @type {Map<string, number>} */
  const counts = new Map();
  for (const warning of warnings) {
    const text = String(warning == null ? '' : warning).trim();
    if (text) counts.set(text, (counts.get(text) || 0) + 1);
  }
  if (counts.size === 0) return null;
  let total = 0;
  counts.forEach((n) => (total += n));

  return h(
    'details',
    { class: 'docx-warnings' },
    h(
      'summary',
      null,
      h('span', { class: 'docx-warnings-title' }, 'Some formatting may differ from Word'),
      h('span', { class: 'docx-warnings-hint' }, `${total} note${total === 1 ? '' : 's'}`),
    ),
    h(
      'ul',
      { class: 'docx-warnings-list' },
      Array.from(counts, ([text, n]) =>
        h('li', null, text, n > 1 ? h('span', { class: 'docx-warning-count' }, `×${n}`) : null),
      ),
    ),
  );
}

// ===== PDF =====
// Read-only PDF view. pdf.js (loaded lazily) draws the pages with its viewer component (PDFViewer: canvas, text layer
// for selection / find, annotation layer for links) inside a VS Code-styled frame: toolbar (outline, page n / N,
// zoom, fit width / page, find), outline sidebar, floating find bar, password prompt. Pages stay white in every theme;
// the chrome follows the theme. Internal links and outline entries jump inside the view; every other link goes to the
// host as openLink (links under the PDF's folder as relative paths, like the docx policy).
//
// Webview constraints (see esbuild.js): the worker runs from a blob: URL of dist/pdf.worker.min.mjs (a webview cannot
// start a worker from its resource URL) and fetches nothing itself (`useWorkerFetch: false`: CMaps and standard fonts
// are fetched on this thread). The CSP allows no WebAssembly (`useWasm: false`): JBIG2 / CCITT / JPEG 2000 images are
// decoded by the asm.js fallbacks bundled into the worker.

/** @typedef {Extract<HostMessage, { type: 'init', kind: 'pdf' }>} PdfInitMessage */
/** @typedef {typeof import('pdfjs-dist')} PdfjsLib */
/** @typedef {{ lib: PdfjsLib, viewerLib: any }} PdfLibraries */

/**
 * Where pdf.js finds the files esbuild.js ships next to dist/viewer.js: the worker script and the data the PDF view
 * loads at run time (CMaps, standard fonts, annotation icons).
 */
const PDF_ASSETS = {
  worker: 'pdf.worker.min.mjs',
  cMaps: 'pdfjs/cmaps/',
  standardFonts: 'pdfjs/standard_fonts/',
  images: 'pdfjs/images/',
};
/** Webview state key: `{ page, zoom, left, top, outline }` of the last position (PdfSavedView). */
const PDF_STATE_KEY = 'pdfView';
/** Zoom names PDFViewer.currentScaleValue understands besides a scale factor. */
const PDF_ZOOM_PRESETS = ['auto', 'page-width', 'page-fit', 'page-actual'];
/** The presets that fit pages to the view (pdfApplyZoom keeps every page inside the width). */
const PDF_FIT_PRESETS = ['auto', 'page-width', 'page-fit'];
/** Room pdf.js leaves next to a page fitted to the width (its SCROLLBAR_PADDING: page margins and borders). */
const PDF_FIT_PADDING = 40;
/** Zoom of a PDF opened for the first time, and of Ctrl+0 (fit width, at most 125 %; like Firefox). */
const PDF_DEFAULT_ZOOM = 'auto';
const PDF_SAVE_DELAY_MS = 250;
/** Canvas redraw delay while zooming with Ctrl+Wheel / pinch (pages are scaled by CSS meanwhile). */
const PDF_WHEEL_ZOOM_DELAY_MS = 400;
/** Page Up / Page Down scroll by this share of the view's height, or by its height less the overlap if that is more. */
const PDF_PAGE_KEY_STEP = 0.875;
const PDF_PAGE_KEY_OVERLAP = 40;
/** Outline levels shown (deeper entries are left out; real outlines are far shallower). */
const PDF_MAX_OUTLINE_DEPTH = 32;
/** pdf.js FindState (web/pdf_find_controller.js). */
const PDF_FIND_STATE = { FOUND: 0, NOT_FOUND: 1, WRAPPED: 2, PENDING: 3 };

const PDF_ICONS = {
  outline: '<svg viewBox="0 0 16 16" width="16" height="16"><path d="M2.5 4h1M2.5 8h1M2.5 12h1M6 4h7.5M6 8h7.5M6 12h7.5" fill="none" stroke="currentColor" stroke-width="1.5" stroke-linecap="round"/></svg>',
  fitWidth: '<svg viewBox="0 0 16 16" width="16" height="16"><rect x="1.5" y="3.5" width="13" height="9" rx="1" fill="none" stroke="currentColor" stroke-width="1.5"/><path d="M4 8h8M4 8l1.8-1.8M4 8l1.8 1.8M12 8l-1.8-1.8M12 8l-1.8 1.8" fill="none" stroke="currentColor" stroke-width="1.5" stroke-linecap="round" stroke-linejoin="round"/></svg>',
  fitPage: '<svg viewBox="0 0 16 16" width="16" height="16"><rect x="3.5" y="1.5" width="9" height="13" rx="1" fill="none" stroke="currentColor" stroke-width="1.5"/><path d="M8 4v8M8 4 6.2 5.8M8 4l1.8 1.8M8 12l-1.8-1.8M8 12l1.8-1.8" fill="none" stroke="currentColor" stroke-width="1.5" stroke-linecap="round" stroke-linejoin="round"/></svg>',
  search: '<svg viewBox="0 0 16 16" width="16" height="16"><circle cx="6.8" cy="6.8" r="4.3" fill="none" stroke="currentColor" stroke-width="1.5"/><path d="m10 10 4 4" stroke="currentColor" stroke-width="1.5" stroke-linecap="round"/></svg>',
};

/**
 * @typedef {object} PdfSavedView  position persisted in the webview state (restored on reopen and after a reload)
 * @property {number} page 1-based page at the top of the view
 * @property {string} zoom PDFViewer.currentScaleValue: a preset name or a scale factor ('1.25')
 * @property {number | null} left PDF-space point at the top-left of the view (pdf.js location), if known
 * @property {number | null} top
 * @property {boolean} outline the outline sidebar is open
 */

/**
 * @typedef {object} PdfDom
 * @property {HTMLElement} app
 * @property {HTMLButtonElement} outlineBtn
 * @property {HTMLButtonElement} prevBtn
 * @property {HTMLButtonElement} nextBtn
 * @property {HTMLInputElement} pageInput
 * @property {HTMLElement} pageCount
 * @property {HTMLButtonElement} zoomOutBtn
 * @property {HTMLButtonElement} zoomLabel
 * @property {HTMLButtonElement} zoomInBtn
 * @property {HTMLButtonElement} fitWidthBtn
 * @property {HTMLButtonElement} fitPageBtn
 * @property {HTMLButtonElement} findBtn
 * @property {HTMLButtonElement} moreBtn
 * @property {HTMLElement} findBar
 * @property {HTMLInputElement} findInput
 * @property {HTMLButtonElement} findCaseBtn
 * @property {HTMLElement} findStatus
 * @property {HTMLButtonElement} findPrevBtn
 * @property {HTMLButtonElement} findNextBtn
 * @property {HTMLElement} sidebar
 * @property {HTMLElement} outline
 * @property {HTMLElement} container  PDFViewer container (absolutely positioned scroller)
 * @property {HTMLElement} viewer     PDFViewer viewer element (.pdfViewer)
 * @property {HTMLElement} overlay    loading message / password prompt over the pages
 */

/**
 * @typedef {object} PdfView
 * @property {boolean} disposed set when the view is replaced: pending pdf.js work then stops touching it
 * @property {string} fileName
 * @property {string | null} baseUrl the PDF's webview URI (relative links resolve against it); null for bytes
 * @property {PdfSavedView | null} saved position to restore once the pages are laid out
 * @property {PdfDom} dom
 * @property {AbortController} abort stops the viewer's own listeners (scroll, resize)
 * @property {PdfjsLib | null} lib
 * @property {any} loadingTask
 * @property {any} pdfDocument
 * @property {any} viewer PDFViewer
 * @property {any} eventBus
 * @property {any} linkService
 * @property {number} pagesCount
 * @property {{ pageNumber: number, scale: number | string, left: number, top: number } | null} location last updateviewarea
 * @property {string | null} zoomPreset the PDF_ZOOM_PRESETS zoom shown (also when pdfApplyZoom lowered a fit zoom to
 *   a scale factor), null for a zoom factor
 * @property {boolean} fitting set while pdfApplyZoom lowers a fit zoom (the scale change keeps zoomPreset)
 * @property {boolean} outlineOpen the user's choice in a wide panel (saved); in a narrow one see wireSidePanel
 * @property {boolean} matchCase
 * @property {number} findState PDF_FIND_STATE of the last find
 * @property {{ pageNumber: number, destArray: any[] } | null} restoreAgain restored position to set once more on
 *   'pagesloaded' (every page has page 1's size until then); dropped when the user moves first
 * @property {(() => void) & { cancel(): void, flush(): void }} saveSoon
 */

const pdfState = {
  /** The PDF view on screen; null when another view (or the error view) is shown. @type {PdfView | null} */
  view: null,
};

/** pdf.js and its viewer component, loaded once per webview. @type {Promise<PdfLibraries> | null} */
let pdfLibraries = null;

/**
 * `init` for kind 'pdf': builds the frame at once, then loads pdf.js and the document (async; failures end in the
 * error view, a password-protected file asks for its password).
 * @param {PdfInitMessage} msg
 */
function showPdf(msg) {
  const fileName = typeof msg.fileName === 'string' && msg.fileName ? msg.fileName : 'file.pdf';
  const source = msg.source && typeof msg.source === 'object' ? msg.source : null;
  const baseUrl = source && 'uri' in source && typeof source.uri === 'string' ? source.uri : null;
  const saved = pdfReadState();
  /** @type {PdfView} */
  const view = {
    disposed: false,
    fileName,
    baseUrl,
    saved,
    dom: pdfBuildDom(fileName),
    abort: new AbortController(),
    lib: null,
    loadingTask: null,
    pdfDocument: null,
    viewer: null,
    eventBus: null,
    linkService: null,
    pagesCount: 0,
    location: null,
    zoomPreset: null,
    fitting: false,
    outlineOpen: saved?.outline ?? false,
    matchCase: false,
    findState: PDF_FIND_STATE.FOUND,
    restoreAgain: null,
    saveSoon: debounce(() => pdfSaveView(view), PDF_SAVE_DELAY_MS),
  };
  pdfState.view = view;
  onDispose(() => pdfDispose(view));

  root.className = 'pdf-app';
  onDispose(() => root.classList.remove('pdf-app', 'pdf-locked'));
  root.replaceChildren(...(msg.banner ? [buildBanner(msg.banner, null)] : []), ...pdfBuildFrame(view));
  pdfWireFrame(view);
  pdfShowLoading(view, null);
  keepScrollerFocus(view.dom.container);
  pdfFocusQuietly(view.dom.container);
  void pdfOpen(view, msg);
}

/**
 * The pages take the focus when the file opens, so the keys scroll at once. Nobody moved the focus there: no ring until it
 * leaves and comes back.
 * @param {HTMLElement} container
 */
function pdfFocusQuietly(container) {
  if (document.activeElement === container) return;
  container.focus({ preventScroll: true });
  container.classList.add('pdf-quiet');
  container.addEventListener('blur', () => container.classList.remove('pdf-quiet'), { once: true });
}

/** @param {PdfView} view */
function pdfDispose(view) {
  view.disposed = true;
  view.saveSoon.flush();
  if (pdfState.view === view) pdfState.view = null;
  view.abort.abort();
  try {
    view.viewer?.setDocument(null);
    view.linkService?.setDocument(null);
  } catch (err) {
    logError('PDF view cleanup failed', err);
  }
  // Destroys the document and its worker; a load still in progress rejects (ignored: the view is disposed).
  view.loadingTask?.destroy().catch(() => {});
}

// ----- PDF: LOADING -----

/** @returns {Promise<PdfLibraries>} */
function pdfLoadLibraries() {
  if (!pdfLibraries) {
    pdfLibraries = (async () => {
      const lib = await import('pdfjs-dist');
      // pdf_viewer.mjs reads the API from globalThis.pdfjsLib (set by pdfjs-dist) while it evaluates: import it second.
      const viewerLib = await import('pdfjs-dist/web/pdf_viewer.mjs');
      lib.GlobalWorkerOptions.workerSrc = await pdfWorkerUrl();
      return { lib, viewerLib };
    })();
    // A failed load (e.g. the worker file could not be read) is tried again by the next init.
    pdfLibraries.catch(() => {
      pdfLibraries = null;
    });
  }
  return pdfLibraries;
}

/**
 * blob: URL of the worker script. The webview cannot start a worker from its resource URL, and a worker cannot fetch
 * webview resources, so the script is fetched here and started from memory (CSP `worker-src blob:`).
 * @returns {Promise<string>}
 */
async function pdfWorkerUrl() {
  const url = new URL(PDF_ASSETS.worker, import.meta.url);
  const response = await fetch(url);
  if (!response.ok) throw new Error(`The PDF worker failed to load (HTTP ${response.status}) from ${url.href}`);
  const blob = new Blob([await response.arrayBuffer()], { type: 'text/javascript' });
  return URL.createObjectURL(blob);
}

/**
 * getDocument source from the init message: the webview URI (range-loaded by pdf.js; also the base of relative links)
 * or the bytes the host read (non-file documents). null when the message carries neither.
 * @param {PdfInitMessage} msg
 * @returns {{ url: string, docBaseUrl: string } | { data: Uint8Array } | null}
 */
function pdfDocumentSource(msg) {
  const source = /** @type {any} */ (msg.source);
  if (!source || typeof source !== 'object') return null;
  if (typeof source.uri === 'string' && source.uri) return { url: source.uri, docBaseUrl: source.uri };
  const data = source.data;
  if (data instanceof Uint8Array) return { data };
  if (data instanceof ArrayBuffer) return { data: new Uint8Array(data) };
  if (Array.isArray(data)) return { data: Uint8Array.from(data) };
  return null;
}

/**
 * Loads pdf.js and the document, then shows it. Ends in the error view on failure (unless the view was replaced).
 * @param {PdfView} view
 * @param {PdfInitMessage} msg
 */
async function pdfOpen(view, msg) {
  try {
    const source = pdfDocumentSource(msg);
    if (!source) throw new Error('The PDF view received no file to display.');
    // pdf.js would fail later with "x is not a function" (or draw part of a page); say plainly that VS Code is too old.
    const missing = missingPdfEngineFeatures();
    if (missing.length > 0) {
      throw Object.assign(new Error(`This web view lacks: ${missing.join(', ')}`), { name: PDF_ENGINE_UNSUPPORTED });
    }
    const { lib, viewerLib } = await pdfLoadLibraries();
    if (view.disposed) return;
    view.lib = lib;
    const task = lib.getDocument({
      ...source,
      cMapUrl: new URL(PDF_ASSETS.cMaps, import.meta.url).href,
      cMapPacked: true,
      standardFontDataUrl: new URL(PDF_ASSETS.standardFonts, import.meta.url).href,
      useWorkerFetch: false,
      useWasm: false,
      // pdf.js warnings (one "Failed to compile PostScript function to wasm" per Type 4 function, as wasm is off on
      // purpose; font quirks) are noise in the console: real failures go through pdfFail and the 'pagerendered' log.
      verbosity: lib.VerbosityLevel.ERRORS,
    });
    view.loadingTask = task;
    task.onPassword = (/** @type {(password: string) => void} */ update, /** @type {number} */ reason) => {
      if (!view.disposed) pdfShowPasswordPrompt(view, reason, update);
    };
    task.onProgress = (/** @type {{ loaded: number, total: number }} */ progress) => {
      if (!view.disposed && !view.pdfDocument && !view.dom.overlay.querySelector('form')) {
        const { loaded, total } = progress;
        pdfShowLoading(view, total > 0 ? clamp(Math.floor((loaded / total) * 100), 0, 100) : null);
      }
    };
    const pdfDocument = await task.promise;
    if (view.disposed) return;
    pdfShowDocument(view, viewerLib, pdfDocument);
  } catch (err) {
    if (view.disposed) return;
    pdfFail(view, err);
  }
}

/**
 * @param {PdfView} view
 * @param {unknown} err
 */
function pdfFail(view, err) {
  const message = `Could not open "${view.fileName}": ${describePdfFailure(err)}`;
  logError(message, err);
  showError({ message, detail: pdfErrorDetail(err) });
}

/**
 * errorDetail for pdf.js errors, which may also arrive as plain `{ name, message }` objects from the worker.
 * @param {unknown} err
 */
function pdfErrorDetail(err) {
  if (!(err instanceof Error) && err && typeof err === 'object' && typeof (/** @type {any} */ (err).message) === 'string') {
    const e = /** @type {{ name?: unknown, message: string }} */ (err);
    return `${typeof e.name === 'string' && e.name ? e.name : 'Error'}: ${e.message}`;
  }
  return errorDetail(err);
}

/**
 * Loading message over the (still empty) page area.
 * @param {PdfView} view
 * @param {number | null} percent
 */
function pdfShowLoading(view, percent) {
  const { overlay } = view.dom;
  const text = percent === null ? 'Loading PDF…' : `Loading PDF… ${percent}%`;
  const current = overlay.querySelector('.pdf-loading');
  if (current) current.textContent = text;
  else {
    const message = h('p', { class: 'fv-boot-message pdf-loading', role: 'status', 'aria-live': 'polite' }, text);
    // Counted from the opening of the page: a message that is already on screen does not go away for a moment.
    message.style.animationDelay = `${Math.round(150 - performance.now())}ms`;
    overlay.replaceChildren(message);
  }
  overlay.hidden = false;
}

/**
 * Asks for the password of an encrypted PDF (again, after a wrong one). The password goes to pdf.js only: it is not
 * logged or kept in the webview state.
 * @param {PdfView} view
 * @param {number} reason pdf.js PasswordResponses: 1 = needed, 2 = incorrect
 * @param {(password: string) => void} update
 */
function pdfShowPasswordPrompt(view, reason, update) {
  const incorrect = reason === (view.lib?.PasswordResponses?.INCORRECT_PASSWORD ?? 2);
  const input = /** @type {HTMLInputElement} */ (
    h('input', {
      class: 'pdf-password-input fv-field',
      type: 'password',
      autocomplete: 'off',
      spellcheck: 'false',
      'aria-label': 'Password',
      'aria-describedby': 'pdf-password-message',
      'aria-invalid': incorrect ? 'true' : null,
    })
  );
  const form = h(
    'form',
    {
      class: 'pdf-password fv-state',
      onsubmit: (/** @type {SubmitEvent} */ event) => {
        event.preventDefault();
        if (view.disposed) return;
        const password = input.value;
        pdfShowLoading(view, null);
        update(password);
      },
    },
    icon(ICONS.lock, 'fv-state-icon'),
    h('h2', { class: 'fv-state-title' }, 'This PDF is locked'),
    h('p', { class: 'fv-state-text', id: 'pdf-password-message' }, describePdfFailure({ name: 'PasswordException', code: reason })),
    h('div', { class: 'pdf-password-row' }, input, h('button', { class: 'fv-btn', type: 'submit' }, 'Open')),
  );
  view.dom.overlay.replaceChildren(form);
  view.dom.overlay.hidden = false;
  view.dom.app.classList.add('pdf-locked');
  input.focus();
}

// ----- PDF: DOCUMENT -----

/**
 * Puts the loaded document into a PDFViewer and connects the toolbar, find bar and outline to it.
 * @param {PdfView} view
 * @param {any} viewerLib pdfjs-dist/web/pdf_viewer.mjs
 * @param {any} pdfDocument PDFDocumentProxy
 */
function pdfShowDocument(view, viewerLib, pdfDocument) {
  const lib = /** @type {PdfjsLib} */ (view.lib);
  const { dom } = view;
  const eventBus = new viewerLib.EventBus();
  const linkService = new viewerLib.PDFLinkService({ eventBus });
  const findController = new viewerLib.PDFFindController({ eventBus, linkService });
  const viewer = new viewerLib.PDFViewer({
    container: dom.container,
    viewer: dom.viewer,
    eventBus,
    linkService,
    findController,
    // View-only: annotations (links, form fields) are drawn but forms are not editable; no annotation editing.
    annotationMode: lib.AnnotationMode.ENABLE,
    annotationEditorMode: lib.AnnotationEditorType.DISABLE,
    imageResourcesPath: new URL(PDF_ASSETS.images, import.meta.url).href,
    abortSignal: view.abort.signal,
  });
  linkService.setViewer(viewer);
  Object.assign(view, { pdfDocument, viewer, eventBus, linkService, pagesCount: pdfDocument.numPages });

  eventBus.on('pagesinit', () => {
    if (!view.disposed) pdfRestoreView(view);
  });
  // Until now every page had the size of the first one: a fit zoom is lowered if a page turned out wider. (Not the
  // whole preset again: pdf.js's 'auto' depends on the current page, which may now be a restored landscape page.)
  eventBus.on('pagesloaded', () => {
    if (view.disposed) return;
    if (view.zoomPreset && PDF_FIT_PRESETS.includes(view.zoomPreset)) pdfKeepTop(view, () => pdfFitWidestPage(view));
    // The restored point was placed with page 1's size for every page: on a page of another size it landed on the
    // wrong spot (even the previous page). Every page has its real size now.
    const again = view.restoreAgain;
    view.restoreAgain = null;
    if (again) viewer.scrollPageIntoView({ ...again, allowNegativeOffset: true });
  });
  eventBus.on('pagechanging', (/** @type {{ pageNumber: number }} */ e) => pdfUpdatePageControls(view, e.pageNumber));
  eventBus.on('scalechanging', (/** @type {{ scale: number, presetValue?: string }} */ e) => {
    if (e.presetValue) view.zoomPreset = e.presetValue;
    else if (!view.fitting) view.zoomPreset = null;
    pdfUpdateZoomControls(view, e.scale);
  });
  eventBus.on('updateviewarea', (/** @type {{ location: PdfView['location'] }} */ e) => {
    if (view.disposed || !e.location) return;
    view.location = e.location;
    view.saveSoon();
  });
  eventBus.on('updatefindcontrolstate', (/** @type {{ state: number, matchesCount: { current: number, total: number } }} */ e) =>
    pdfUpdateFindStatus(view, e.state, e.matchesCount),
  );
  eventBus.on('updatefindmatchescount', (/** @type {{ matchesCount: { current: number, total: number } }} */ e) =>
    pdfUpdateFindStatus(view, null, e.matchesCount),
  );
  /** @type {Set<number>} */
  const failedPages = new Set();
  eventBus.on('pagerendered', (/** @type {{ pageNumber: number, error?: any }} */ e) => {
    if (view.disposed || !e.error || e.error?.name === 'RenderingCancelledException' || failedPages.has(e.pageNumber)) return;
    failedPages.add(e.pageNumber);
    log('warn', `Page ${e.pageNumber} of ${view.fileName} could not be rendered completely: ${pdfErrorDetail(e.error)}`);
  });

  // A document without pages, or whose first page cannot be read (broken page tree or cross-reference table), would
  // leave the frame empty: PDFViewer needs page 1 to lay out every page and only logs to the console when it fails.
  if (view.pagesCount < 1) {
    pdfFail(view, new Error('This PDF has no pages.'));
    return;
  }
  viewer.setDocument(pdfDocument);
  linkService.setDocument(pdfDocument, null);
  viewer.pagesPromise?.catch((/** @type {unknown} */ err) => {
    if (!view.disposed && view.viewer === viewer) pdfFail(view, err);
  });

  dom.overlay.hidden = true;
  dom.overlay.replaceChildren();
  dom.app.classList.remove('pdf-locked');
  dom.pageCount.textContent = `of ${view.pagesCount}`;
  dom.pageInput.disabled = false;
  for (const btn of [dom.zoomOutBtn, dom.zoomLabel, dom.zoomInBtn, dom.fitWidthBtn, dom.fitPageBtn, dom.findBtn, dom.moreBtn]) btn.disabled = false;
  pdfUpdatePageControls(view, 1);
  // Not away from a tool the user is in (the "More" menu, the outline button).
  if (document.activeElement === document.body) pdfFocusQuietly(dom.container);
  void pdfLoadOutline(view);
}

/**
 * pagesinit: zoom and position of the last visit (or the default zoom at the top).
 * @param {PdfView} view
 */
function pdfRestoreView(view) {
  const { viewer } = view;
  const saved = view.saved;
  pdfApplyZoom(view, saved ? saved.zoom : PDF_DEFAULT_ZOOM);
  if (!saved) return;
  const pageNumber = clamp(saved.page, 1, view.pagesCount);
  if (pageNumber === saved.page && saved.left !== null && saved.top !== null) {
    const destArray = [null, { name: 'XYZ' }, saved.left, saved.top, null];
    viewer.scrollPageIntoView({ pageNumber, destArray, allowNegativeOffset: true });
    // Set again on 'pagesloaded', when the pages above and this one have their real sizes (unless the user moved).
    if (pageNumber > 1) view.restoreAgain = { pageNumber, destArray };
  } else if (pageNumber > 1) {
    viewer.currentPageNumber = pageNumber;
  }
}

/** @returns {PdfSavedView | null} */
function pdfReadState() {
  try {
    const value = /** @type {any} */ (getStateKey(PDF_STATE_KEY));
    if (!value || typeof value !== 'object') return null;
    /** @param {unknown} n */
    const coord = (n) => (typeof n === 'number' && Number.isFinite(n) ? n : null);
    return {
      page: Number.isInteger(value.page) && value.page >= 1 ? value.page : 1,
      zoom: pdfZoomValue(value.zoom),
      left: coord(value.left),
      top: coord(value.top),
      outline: value.outline === true,
    };
  } catch {
    return null;
  }
}

/**
 * PDFViewer.currentScaleValue for a zoom from the state or a pdf.js location: a preset name, a percentage (125)
 * as a scale factor ('1.25'), or a scale factor saved by pdfSaveView ('1.6').
 * @param {unknown} zoom
 */
function pdfZoomValue(zoom) {
  if (typeof zoom === 'string' && PDF_ZOOM_PRESETS.includes(zoom)) return zoom;
  if (typeof zoom === 'number' && Number.isFinite(zoom) && zoom > 0) return String(clamp(zoom, 10, 2500) / 100);
  if (typeof zoom === 'string' && /^\d*\.?\d+$/.test(zoom) && Number(zoom) > 0) return String(clamp(Number(zoom), 0.1, 25));
  return PDF_DEFAULT_ZOOM;
}

/** @param {PdfView} view */
function pdfSaveView(view) {
  const location = view.location;
  if (!location) return; // nothing shown yet: keep the previous position
  /** @type {PdfSavedView} */
  const saved = {
    page: location.pageNumber,
    zoom: view.zoomPreset ?? pdfZoomValue(location.scale),
    left: Math.round(location.left),
    top: Math.round(location.top),
    outline: view.outlineOpen,
  };
  view.saved = saved;
  setStateKey(PDF_STATE_KEY, saved);
}

// ----- PDF: FRAME (toolbar, find bar, sidebar, pages) -----

/**
 * @param {string} fileName
 * @returns {PdfDom}
 */
function pdfBuildDom(fileName) {
  /**
   * @param {string} title tooltip (with the shortcut)
   * @param {string} label accessible name
   * @param {Node | string} content
   * @param {Record<string, any>} [attrs]
   */
  const button = (title, label, content, attrs) =>
    /** @type {HTMLButtonElement} */ (h('button', { class: 'fv-icon-btn', type: 'button', title, 'aria-label': label, disabled: true, ...attrs }, content));
  const viewer = h('div', { class: 'pdfViewer' });
  return {
    app: root,
    outlineBtn: button('Outline', 'Outline', icon(PDF_ICONS.outline), { 'aria-pressed': 'false', 'aria-controls': 'pdf-sidebar' }),
    prevBtn: button('Previous page', 'Previous page', icon(ICONS.chevronUp)),
    nextBtn: button('Next page', 'Next page', icon(ICONS.chevronDown)),
    pageInput: /** @type {HTMLInputElement} */ (
      h('input', { class: 'pdf-page-input fv-field', type: 'text', inputmode: 'numeric', autocomplete: 'off', spellcheck: 'false', 'aria-label': 'Page number', title: 'Page number', disabled: true })
    ),
    pageCount: h('span', { class: 'pdf-page-count' }),
    zoomOutBtn: button('Zoom out (Ctrl+-)', 'Zoom out', icon(ICONS.minus), { class: 'fv-icon-btn fv-zoom-btn' }),
    zoomLabel: /** @type {HTMLButtonElement} */ (h('button', { class: 'fv-zoom-label pdf-zoom-label', type: 'button', title: 'Reset zoom (Ctrl+0)', 'aria-label': 'Reset zoom', disabled: true }, '100%')),
    zoomInBtn: button('Zoom in (Ctrl+=)', 'Zoom in', icon(ICONS.plus), { class: 'fv-icon-btn fv-zoom-btn' }),
    fitWidthBtn: button('Fit width', 'Fit width', icon(PDF_ICONS.fitWidth), { 'aria-pressed': 'false' }),
    fitPageBtn: button('Fit page', 'Fit page', icon(PDF_ICONS.fitPage), { 'aria-pressed': 'false' }),
    findBtn: button('Find (Ctrl+F)', 'Find', icon(PDF_ICONS.search), { 'aria-expanded': 'false', 'aria-controls': 'pdf-findbar' }),
    moreBtn: buildMoreButton(() => /** @type {HTMLElement} */ (root.querySelector('.pdf-toolbar'))),
    findBar: h('div', { class: 'pdf-findbar fv-float', id: 'pdf-findbar', role: 'search', hidden: true }),
    findInput: /** @type {HTMLInputElement} */ (
      h('input', { class: 'pdf-find-input fv-field', type: 'text', placeholder: 'Find', autocomplete: 'off', spellcheck: 'false', 'aria-label': 'Find in document' })
    ),
    findCaseBtn: /** @type {HTMLButtonElement} */ (h('button', { class: 'pdf-find-option fv-icon-btn', type: 'button', title: 'Match Case', 'aria-label': 'Match case', 'aria-pressed': 'false' }, 'Aa')),
    findStatus: h('span', { class: 'pdf-find-status', role: 'status', 'aria-live': 'polite' }),
    findPrevBtn: button('Previous match (Shift+Enter)', 'Previous match', icon(ICONS.chevronUp), { disabled: false }),
    findNextBtn: button('Next match (Enter)', 'Next match', icon(ICONS.chevronDown), { disabled: false }),
    sidebar: h('nav', { class: 'pdf-sidebar fv-side', id: 'pdf-sidebar', 'aria-label': 'Outline', hidden: true }),
    outline: h('div', { class: 'pdf-outline' }),
    container: h('div', { class: 'pdf-container', tabindex: '0', role: 'document', 'aria-label': fileName }, viewer),
    viewer,
    overlay: h('div', { class: 'pdf-overlay' }),
  };
}

/**
 * The view's top-level parts (after the optional banner): toolbar and body (sidebar + pages, find bar floating).
 * @param {PdfView} view
 * @returns {HTMLElement[]}
 */
function pdfBuildFrame(view) {
  const d = view.dom;
  const closeFind = h(
    'button',
    { class: 'fv-icon-btn', type: 'button', title: 'Close (Escape)', 'aria-label': 'Close find', onclick: () => pdfCloseFind(view) },
    icon(ICONS.close),
  );
  d.findBar.append(d.findInput, d.findCaseBtn, d.findStatus, d.findPrevBtn, d.findNextBtn, closeFind);
  d.sidebar.append(d.outline);

  const toolbar = h(
    'div',
    { class: 'pdf-toolbar fv-bar', role: 'toolbar', 'aria-label': 'PDF toolbar' },
    d.outlineBtn,
    h('span', { class: 'pdf-group-pages fv-group', role: 'group', 'aria-label': 'Pages' }, d.prevBtn, d.nextBtn, d.pageInput, d.pageCount),
    h('span', { class: 'pdf-spacer' }),
    d.findBtn,
    h('span', { class: 'fv-group fv-overflow', role: 'group', 'aria-label': 'Zoom' }, d.zoomOutBtn, d.zoomLabel, d.zoomInBtn, d.fitWidthBtn, d.fitPageBtn),
    d.moreBtn,
  );
  d.moreBtn.disabled = true;
  const main = h('div', { class: 'pdf-main' }, d.container, d.overlay, d.findBar);
  return [toolbar, h('div', { class: 'pdf-body' }, d.sidebar, main)];
}

/** @param {PdfView} view */
function pdfWireFrame(view) {
  const d = view.dom;
  d.outlineBtn.addEventListener('click', () => pdfToggleOutline(view));
  d.outline.addEventListener('keydown', pdfOnOutlineKeyDown);
  wireSidePanel(d.sidebar, d.outlineBtn, d.container, (open) => pdfShowOutline(view, open), () => view.outlineOpen);
  d.prevBtn.addEventListener('click', () => view.viewer?.previousPage());
  d.nextBtn.addEventListener('click', () => view.viewer?.nextPage());
  d.zoomOutBtn.addEventListener('click', () => pdfZoomBy(view, -1));
  d.zoomInBtn.addEventListener('click', () => pdfZoomBy(view, 1));
  d.zoomLabel.addEventListener('click', () => pdfSetZoom(view, PDF_DEFAULT_ZOOM));
  d.fitWidthBtn.addEventListener('click', () => pdfSetZoom(view, 'page-width'));
  d.fitPageBtn.addEventListener('click', () => pdfSetZoom(view, 'page-fit'));
  d.findBtn.addEventListener('click', () => (d.findBar.hidden ? pdfOpenFind(view) : pdfCloseFind(view)));

  d.pageInput.addEventListener('focus', () => d.pageInput.select());
  d.pageInput.addEventListener('change', () => pdfGoToTypedPage(view));
  d.pageInput.addEventListener('keydown', (e) => {
    if (e.key === 'Enter') pdfGoToTypedPage(view);
    else if (e.key === 'Escape') {
      pdfUpdatePageControls(view, view.viewer?.currentPageNumber ?? 1);
      d.container.focus({ preventScroll: true });
    }
  });
  d.pageInput.addEventListener('blur', () => {
    if (view.viewer) d.pageInput.value = String(view.viewer.currentPageNumber);
  });

  d.findInput.addEventListener('input', () => pdfFind(view, '', false));
  d.findInput.addEventListener('keydown', (e) => {
    if (e.key === 'Enter' && !e.isComposing) {
      e.preventDefault();
      pdfFind(view, 'again', e.shiftKey);
    }
  });
  d.findCaseBtn.addEventListener('click', () => {
    view.matchCase = !view.matchCase;
    d.findCaseBtn.setAttribute('aria-pressed', String(view.matchCase));
    pdfFind(view, 'casesensitivitychange', false);
  });
  d.findPrevBtn.addEventListener('click', () => pdfFind(view, 'again', true));
  d.findNextBtn.addEventListener('click', () => pdfFind(view, 'again', false));

  // Links in the pages: pdf.js follows internal ones itself (and cancels the click); the rest go to the host. The
  // click must not reach VS Code's own link handler on the window either (it would open the href directly).
  listen(d.container, 'click', (e) => pdfOnLinkClick(view, e));
  listen(d.container, 'auxclick', (e) => pdfOnLinkClick(view, e));
  listen(d.container, 'wheel', (e) => pdfOnWheel(view, e), { passive: false });
  // The user moves before the pages are laid out: the restored position is not set again over theirs.
  const keepUserPosition = () => (view.restoreAgain = null);
  for (const type of ['wheel', 'touchstart']) listen(d.container, type, keepUserPosition, { passive: true });
  listen(d.app, 'pointerdown', keepUserPosition, true);
  listen(window, 'keydown', keepUserPosition, true);
  // Capture phase: runs before VS Code's keydown listener on the window, which forwards keys to the workbench (where
  // Ctrl+= would zoom the whole window); handled keys stop there.
  listen(window, 'keydown', (e) => pdfOnKeyDown(view, e), true);

  // PDFViewer does not refit 'auto' / 'page-width' / 'page-fit' when its container is resized (window, sidebar,
  // dismissed banner): the pdf.js app does that itself, and so does this view.
  let lastSize = '';
  let frame = 0;
  const observer = new ResizeObserver(() => {
    cancelAnimationFrame(frame);
    frame = requestAnimationFrame(() => {
      const size = `${d.container.clientWidth}x${d.container.clientHeight}`;
      if (size === lastSize || view.disposed) return;
      lastSize = size;
      if (view.zoomPreset) pdfApplyZoom(view, view.zoomPreset);
    });
  });
  observer.observe(d.container);
  onDispose(() => {
    observer.disconnect();
    cancelAnimationFrame(frame);
  });
}

/**
 * @param {PdfView} view
 * @param {number} pageNumber
 */
function pdfUpdatePageControls(view, pageNumber) {
  if (view.disposed) return;
  const d = view.dom;
  if (document.activeElement !== d.pageInput) d.pageInput.value = String(pageNumber);
  d.prevBtn.disabled = !view.pdfDocument || pageNumber <= 1;
  d.nextBtn.disabled = !view.pdfDocument || pageNumber >= view.pagesCount;
}

/**
 * @param {PdfView} view
 * @param {number} scale
 */
function pdfUpdateZoomControls(view, scale) {
  if (view.disposed) return;
  const d = view.dom;
  d.zoomLabel.textContent = `${Math.round(scale * 100)}%`;
  d.zoomLabel.dataset.value = d.zoomLabel.textContent;
  // The text alone would be read as "125% button": say what the button does.
  d.zoomLabel.setAttribute('aria-label', `Reset zoom (current ${Math.round(scale * 100)}%)`);
  d.fitWidthBtn.setAttribute('aria-pressed', String(view.zoomPreset === 'page-width'));
  d.fitPageBtn.setAttribute('aria-pressed', String(view.zoomPreset === 'page-fit'));
}

/** @param {PdfView} view */
function pdfGoToTypedPage(view) {
  const d = view.dom;
  if (!view.viewer) return;
  const n = Number.parseInt(d.pageInput.value.trim(), 10);
  if (Number.isInteger(n)) pdfGoToPage(view, n);
  d.pageInput.value = String(view.viewer.currentPageNumber);
  d.pageInput.select();
}

/**
 * @param {PdfView} view
 * @param {number} pageNumber clamped to the document
 */
function pdfGoToPage(view, pageNumber) {
  if (!view.viewer || view.pagesCount < 1) return;
  view.viewer.currentPageNumber = clamp(Math.trunc(pageNumber), 1, view.pagesCount);
}

/**
 * @param {PdfView} view
 * @param {string} value PDFViewer.currentScaleValue
 */
function pdfSetZoom(view, value) {
  if (view.viewer && view.pdfDocument) pdfApplyZoom(view, value);
}

/**
 * Sets the zoom: a scale factor or a PDF_ZOOM_PRESETS name. pdf.js fits 'auto' / 'page-width' / 'page-fit' to the
 * CURRENT page only, so a wider page (a landscape page in a portrait document) stuck out of the view: a horizontal
 * scroll bar at "Fit width", and pdf.js's find, which scrolls each match to the horizontal centre, moved the pages left
 * and right. Like the browser's PDF viewer, a fit zoom here also keeps the widest page inside the view.
 * @param {PdfView} view
 * @param {string} value
 */
function pdfApplyZoom(view, value) {
  const { viewer } = view;
  if (!viewer) return;
  pdfKeepTop(view, () => {
    viewer.currentScaleValue = value;
    view.zoomPreset = PDF_ZOOM_PRESETS.includes(value) ? value : null;
    if (PDF_FIT_PRESETS.includes(value)) pdfFitWidestPage(view);
  });
}

/**
 * A new zoom puts the view at the edge of page 1; at the very top, the gap above the page stays in view (at "Fit page" the
 * page needs that room).
 * @param {PdfView} view
 * @param {() => void} zoom
 */
function pdfKeepTop(view, zoom) {
  const { container } = view.dom;
  const atTop = container.scrollTop <= 2; // a restored position is rounded
  zoom();
  if (!atTop) return;
  if (view.zoomPreset === 'page-fit') view.viewer.scrollPageIntoView({ pageNumber: 1 });
  else container.scrollTop = 0;
  view.viewer.update();
}

/**
 * Lowers the zoom of a fit preset so that the widest page fits the view's width too (no horizontal scroll bar; find,
 * which scrolls a match to the horizontal centre, then cannot move the pages sideways). Never raises it.
 * @param {PdfView} view
 */
function pdfFitWidestPage(view) {
  const { viewer } = view;
  if (!viewer) return;
  const width = view.dom.container.clientWidth - PDF_FIT_PADDING;
  let fit = Infinity;
  for (let i = 0; i < view.pagesCount; i++) {
    const page = viewer.getPageView(i);
    if (page && page.width > 0) fit = Math.min(fit, (width / page.width) * page.scale);
  }
  if (!(fit > 0 && fit < viewer.currentScale - 1e-4)) return;
  view.fitting = true;
  try {
    viewer.currentScale = fit;
  } finally {
    view.fitting = false;
  }
}

/**
 * @param {PdfView} view
 * @param {number} steps > 0 zooms in
 */
function pdfZoomBy(view, steps) {
  if (view.viewer && view.pdfDocument) view.viewer.updateScale({ steps });
}

/**
 * Ctrl+Wheel (and touchpad pinch, which arrives as Ctrl+Wheel) zooms around the pointer.
 * @param {PdfView} view
 * @param {WheelEvent} e
 */
function pdfOnWheel(view, e) {
  if (!(e.ctrlKey || e.metaKey)) return;
  e.preventDefault();
  const { viewer } = view;
  if (!viewer || !view.pdfDocument || e.deltaY === 0) return;
  const c = view.dom.container;
  const rect = c.getBoundingClientRect();
  // pdf.js subtracts the container's offsetLeft / offsetTop from `origin`.
  const origin = [e.clientX - rect.left + c.offsetLeft, e.clientY - rect.top + c.offsetTop];
  const pinch = e.deltaMode === WheelEvent.DOM_DELTA_PIXEL && Math.abs(e.deltaY) < 50;
  if (pinch) viewer.updateScale({ scaleFactor: Math.exp(-e.deltaY / 100), origin, drawingDelay: PDF_WHEEL_ZOOM_DELAY_MS });
  else viewer.updateScale({ steps: e.deltaY < 0 ? 1 : -1, origin, drawingDelay: PDF_WHEEL_ZOOM_DELAY_MS });
}

/**
 * True when typing keys belong to the focused element (page number, find text, password).
 * @param {EventTarget | null} target
 */
function pdfIsTextField(target) {
  if (!(target instanceof HTMLElement)) return false;
  if (target.isContentEditable || target.tagName === 'TEXTAREA' || target.tagName === 'SELECT') return true;
  return target instanceof HTMLInputElement && !['checkbox', 'radio', 'button', 'submit', 'reset'].includes(target.type);
}

/**
 * View shortcuts: Ctrl+F find, F3 / Shift+F3 and Ctrl+G / Ctrl+Shift+G next / previous match, Alt+C match case,
 * Ctrl+= / Ctrl+- / Ctrl+0 zoom, Page Up / Page Down one screen up / down (a page at "Fit page"), Home / End top /
 * bottom of the document, Escape closes the find bar. Arrow keys and Space scroll the focused pages natively.
 * @param {PdfView} view
 * @param {KeyboardEvent} e
 */
function pdfOnKeyDown(view, e) {
  const ctrl = e.ctrlKey || e.metaKey;
  if (e.isComposing || view.disposed || (!ctrl && e.target instanceof Element && e.target.closest('.fv-menu'))) return;
  const key = e.key;
  const d = view.dom;
  // Next / previous match work while the find bar is open with a query (else Ctrl+G stays VS Code's).
  const findQuery = !d.findBar.hidden && d.findInput.value !== '';
  /** @type {(() => void) | null} */
  let action = null;
  if (ctrl && !e.altKey) {
    if (!e.shiftKey && (key === 'f' || key === 'F')) action = () => pdfOpenFind(view);
    else if (key === '+' || key === '=' || e.code === 'NumpadAdd') action = () => pdfZoomBy(view, 1);
    else if (key === '-' || key === '_' || e.code === 'NumpadSubtract') action = () => pdfZoomBy(view, -1);
    else if (key === '0' || e.code === 'Numpad0') action = () => pdfSetZoom(view, PDF_DEFAULT_ZOOM);
    else if ((key === 'g' || key === 'G') && findQuery) action = () => pdfFind(view, 'again', e.shiftKey);
  }
  // F3 / Shift+F3 like VS Code's find widget (and the browser's PDF viewer); with no query, F3 opens the find bar.
  if (!action && key === 'F3' && !ctrl && !e.altKey && view.viewer) {
    action = findQuery ? () => pdfFind(view, 'again', e.shiftKey) : () => pdfOpenFind(view);
  }
  if (!action && e.altKey && !ctrl && !e.shiftKey && e.code === 'KeyC' && !d.findBar.hidden) action = () => d.findCaseBtn.click();
  // Home / End in the outline move in the outline (pdfOnOutlineKeyDown), not in the pages.
  const inOutline = e.target instanceof Node && d.sidebar.contains(e.target);
  if (!action && !e.altKey && !e.shiftKey && !pdfIsTextField(e.target)) {
    if (!ctrl && (key === 'PageDown' || key === 'PageUp')) action = () => pdfPageKey(view, key === 'PageDown' ? 1 : -1);
    else if ((key === 'Home' || key === 'End') && !inOutline) action = () => pdfScrollToEnd(view, key === 'End');
  }
  if (
    !action &&
    key === 'Escape' &&
    !ctrl &&
    !e.altKey &&
    !e.shiftKey &&
    !view.dom.findBar.hidden &&
    (e.target === view.dom.findInput || !pdfIsTextField(e.target))
  ) {
    action = () => pdfCloseFind(view);
  }
  if (!action) return;
  e.preventDefault();
  e.stopPropagation();
  action();
}

/**
 * Page Up / Page Down: one screen up / down, less a little overlap (like the browser's own paging), so no part of a
 * page is skipped; at "Fit page", where a page fills the screen, the previous / next page (like pdf.js's app).
 * @param {PdfView} view
 * @param {number} dir 1 = down
 */
function pdfPageKey(view, dir) {
  const { viewer } = view;
  if (!viewer || !view.pdfDocument) return;
  if (view.zoomPreset === 'page-fit') {
    if (dir > 0) viewer.nextPage();
    else viewer.previousPage();
    return;
  }
  const c = view.dom.container;
  c.scrollTop += dir * Math.max(c.clientHeight * PDF_PAGE_KEY_STEP, c.clientHeight - PDF_PAGE_KEY_OVERLAP);
}

/**
 * Home / End (also with Ctrl): the top / the bottom of the document (not the top of the last page).
 * @param {PdfView} view
 * @param {boolean} end
 */
function pdfScrollToEnd(view, end) {
  if (!view.viewer || !view.pdfDocument) return;
  const c = view.dom.container;
  c.scrollTop = end ? c.scrollHeight : 0;
}

// ----- PDF: FIND -----

/** @param {PdfView} view */
function pdfOpenFind(view) {
  if (!view.viewer) return;
  const d = view.dom;
  if (sideFloats()) pdfShowOutline(view, false); // it lies over the matches
  // Reopened with the last query: its matches are highlighted again (closing removed them), so the "n of m" shown
  // still matches the page, like VS Code's find widget.
  if (d.findBar.hidden && d.findInput.value) pdfFind(view, 'highlightallchange', false);
  d.findBar.hidden = false;
  d.findBtn.setAttribute('aria-expanded', 'true');
  d.findInput.focus();
  d.findInput.select();
}

/** @param {PdfView} view */
function pdfCloseFind(view) {
  const d = view.dom;
  if (d.findBar.hidden) return;
  d.findBar.hidden = true;
  d.findBtn.setAttribute('aria-expanded', 'false');
  view.eventBus?.dispatch('findbarclose', { source: view });
  d.container.focus({ preventScroll: true });
}

/**
 * Runs a search in the PDFFindController ('' = the query changed, 'again' = next / previous match,
 * 'highlightallchange' = highlight the current matches again without moving).
 * @param {PdfView} view
 * @param {'' | 'again' | 'casesensitivitychange' | 'highlightallchange'} type
 * @param {boolean} findPrevious
 */
function pdfFind(view, type, findPrevious) {
  if (!view.eventBus) return;
  view.eventBus.dispatch('find', {
    source: view,
    type,
    query: view.dom.findInput.value,
    caseSensitive: view.matchCase,
    entireWord: false,
    highlightAll: true,
    findPrevious,
    matchDiacritics: false,
  });
}

/**
 * "3 of 12" / "No results" next to the find field.
 * @param {PdfView} view
 * @param {number | null} state PDF_FIND_STATE, or null for a count update only
 * @param {{ current: number, total: number } | undefined} matchesCount
 */
function pdfUpdateFindStatus(view, state, matchesCount) {
  if (view.disposed) return;
  const d = view.dom;
  if (state !== null) view.findState = state;
  const total = matchesCount?.total ?? 0;
  const current = matchesCount?.current ?? 0;
  let text = '';
  if (d.findInput.value) {
    if (total > 0) text = current > 0 ? `${current} of ${total}` : `${total} found`;
    else if (view.findState === PDF_FIND_STATE.PENDING) text = 'Searching…';
    else if (view.findState === PDF_FIND_STATE.NOT_FOUND) text = 'No results';
  }
  d.findStatus.textContent = text;
  d.findInput.classList.toggle('fv-invalid', text === 'No results');
}

// ----- PDF: OUTLINE -----

/** @param {PdfView} view */
async function pdfLoadOutline(view) {
  /** @type {any[] | null} */
  let outline = null;
  try {
    outline = await view.pdfDocument.getOutline();
  } catch (err) {
    log('warn', `The outline of ${view.fileName} could not be read: ${pdfErrorDetail(err)}`);
  }
  if (view.disposed) return;
  const d = view.dom;
  if (!Array.isArray(outline) || outline.length === 0) {
    d.outlineBtn.disabled = true;
    d.outlineBtn.title = 'Outline (this PDF has none)';
    return;
  }
  d.outline.replaceChildren(pdfBuildOutlineList(view, outline, 0));
  d.outlineBtn.disabled = false;
  if (view.outlineOpen && !sideFloats()) pdfShowOutline(view, true);
}

/**
 * Nested list of outline entries; an entry with children gets an expand / collapse button (collapsed when the PDF
 * says so: a negative /Count).
 * @param {PdfView} view
 * @param {any[]} items pdf.js outline nodes
 * @param {number} depth
 * @returns {HTMLElement}
 */
function pdfBuildOutlineList(view, items, depth) {
  const list = h('ul', { class: 'pdf-outline-list', role: depth === 0 ? null : 'group' });
  for (const item of items) {
    if (!item || typeof item !== 'object') continue;
    const title = String(item.title ?? '').replace(/\0/g, '').trim() || 'Untitled';
    const classes = ['pdf-outline-link', item.bold ? 'pdf-outline-bold' : '', item.italic ? 'pdf-outline-italic' : ''].filter(Boolean).join(' ');
    const link = h('button', { class: classes, type: 'button', title, onclick: () => pdfFollowOutlineItem(view, item) }, title);
    const children = Array.isArray(item.items) && item.items.length > 0 && depth + 1 < PDF_MAX_OUTLINE_DEPTH ? item.items : null;
    const li = h('li', { class: 'pdf-outline-item' });
    if (children) {
      const sub = pdfBuildOutlineList(view, children, depth + 1);
      const expanded = !(typeof item.count === 'number' && item.count < 0);
      sub.hidden = !expanded;
      const toggle = h(
        'button',
        {
          class: 'fv-icon-btn pdf-outline-toggle',
          type: 'button',
          // Its own name: the entry's button next to it (which goes to the entry) is named after the title.
          'aria-label': `${expanded ? 'Collapse' : 'Expand'} ${title}`,
          'aria-expanded': String(expanded),
          onclick: () => {
            sub.hidden = !sub.hidden;
            toggle.setAttribute('aria-expanded', String(!sub.hidden));
            toggle.setAttribute('aria-label', `${sub.hidden ? 'Expand' : 'Collapse'} ${title}`);
          },
        },
        icon(ICONS.chevronRight),
      );
      li.append(h('div', { class: 'pdf-outline-row' }, toggle, link), sub);
    } else {
      li.append(h('div', { class: 'pdf-outline-row' }, h('span', { class: 'pdf-outline-indent' }), link));
    }
    list.append(li);
  }
  return list;
}

/**
 * Tree keys in the outline, like a VS Code tree: Up / Down previous / next entry shown, Right expands (or goes to the
 * first child), Left collapses (or goes to the parent), Home / End first / last entry shown.
 * @param {KeyboardEvent} e
 */
function pdfOnOutlineKeyDown(e) {
  if (e.altKey || e.ctrlKey || e.metaKey || e.shiftKey || e.isComposing) return;
  const outline = e.currentTarget instanceof HTMLElement ? e.currentTarget : null;
  const li = e.target instanceof HTMLElement ? e.target.closest('.pdf-outline-item') : null;
  if (!outline || !li) return;
  /** @param {Element | null | undefined} item */
  const linkOf = (item) => /** @type {HTMLElement | null} */ (item?.querySelector(':scope > .pdf-outline-row > .pdf-outline-link') ?? null);
  // Entries inside a collapsed (hidden) list have no layout box.
  const links = [.../** @type {NodeListOf<HTMLElement>} */ (outline.querySelectorAll('.pdf-outline-link'))].filter((el) => el.getClientRects().length > 0);
  const i = links.indexOf(/** @type {HTMLElement} */ (linkOf(li)));
  const toggle = /** @type {HTMLElement | null} */ (li.querySelector(':scope > .pdf-outline-row > .pdf-outline-toggle'));
  const sub = /** @type {HTMLElement | null} */ (li.querySelector(':scope > ul'));
  /** @type {HTMLElement | null | undefined} */
  let next = null;
  switch (e.key) {
    case 'ArrowDown':
      next = links[i + 1];
      break;
    case 'ArrowUp':
      next = i > 0 ? links[i - 1] : null;
      break;
    case 'Home':
      next = links[0];
      break;
    case 'End':
      next = links[links.length - 1];
      break;
    case 'ArrowRight':
      if (sub && toggle && sub.hidden) toggle.click();
      else if (sub) next = linkOf(sub.querySelector(':scope > .pdf-outline-item'));
      break;
    case 'ArrowLeft':
      if (sub && toggle && !sub.hidden) toggle.click();
      else next = linkOf(li.parentElement?.closest('.pdf-outline-item'));
      break;
    default:
      return;
  }
  e.preventDefault();
  e.stopPropagation();
  next?.focus();
}

/**
 * @param {PdfView} view
 * @param {any} item pdf.js outline node: dest (in-document), url (external), action (named) or setOCGState
 */
function pdfFollowOutlineItem(view, item) {
  const ls = view.linkService;
  if (!ls || view.disposed) return;
  if (sideFloats()) pdfShowOutline(view, false); // it lies over the page it went to
  if (item.dest) {
    Promise.resolve(ls.goToDestination(item.dest)).catch((/** @type {unknown} */ err) =>
      log('warn', `Outline entry "${String(item.title ?? '')}" points to a missing destination: ${pdfErrorDetail(err)}`),
    );
  } else if (typeof item.url === 'string' && item.url) {
    post({ type: 'openLink', href: pdfLinkHref(item.url, view.baseUrl) });
  } else if (item.action) {
    ls.executeNamedAction(item.action);
  } else if (item.setOCGState) {
    void ls.executeSetOCGState(item.setOCGState);
  }
}

/** @param {PdfView} view */
function pdfToggleOutline(view) {
  const open = Boolean(view.dom.sidebar.hidden);
  if (!sideFloats()) {
    view.outlineOpen = open;
    view.saveSoon();
  }
  pdfShowOutline(view, open);
}

/**
 * @param {PdfView} view
 * @param {boolean} open
 */
function pdfShowOutline(view, open) {
  const d = view.dom;
  if (open && d.outlineBtn.disabled) return;
  if (!open && d.sidebar.contains(document.activeElement)) d.container.focus({ preventScroll: true });
  d.sidebar.hidden = !open;
  d.outlineBtn.setAttribute('aria-pressed', String(open));
}

// ----- PDF: LINKS -----

/**
 * @param {PdfView} view
 * @param {MouseEvent} event click / auxclick in the pages
 */
function pdfOnLinkClick(view, event) {
  if (event.type === 'auxclick' && event.button !== 1) return;
  const target = event.target instanceof Element ? event.target : null;
  const link = target?.closest('a');
  if (!(link instanceof HTMLAnchorElement) || !view.dom.container.contains(link)) return;
  event.stopPropagation();
  if (event.defaultPrevented) return; // pdf.js followed it (destination, named action)
  event.preventDefault();
  const href = (link.getAttribute('href') || '').trim();
  if (!href || href.startsWith('#')) return;
  post({ type: 'openLink', href: pdfLinkHref(link.href, view.baseUrl) });
}

/**
 * openLink href for a link pdf.js resolved against the PDF's webview URI: a target in the same resource origin (a
 * relative link to a file next to the PDF, a GoToR action) becomes a path relative to the PDF's folder again, which
 * the host resolves and opens in VS Code; other links (http, https, mailto) are sent as they are.
 * @param {string} href absolute URL
 * @param {string | null} baseUrl
 * @returns {string}
 */
function pdfLinkHref(href, baseUrl) {
  if (!baseUrl) return href;
  let url;
  let base;
  try {
    url = new URL(href);
    base = new URL(baseUrl);
  } catch {
    return href;
  }
  if (url.origin === 'null' || url.origin !== base.origin) return href;
  const from = base.pathname.split('/').slice(0, -1);
  const to = url.pathname.split('/');
  let common = 0;
  while (common < from.length && common < to.length - 1 && from[common] === to[common]) common++;
  const relative = [...Array(from.length - common).fill('..'), ...to.slice(common)].join('/');
  return relative + url.hash;
}

// ===== PPTX =====
// Read-only presentation view: thumbnail strip (virtualised; hidden slides marked) + the current slide scaled to fit
// (zoom −/+/fit) + speaker notes. The host sends the deck outline at init (PptxDeckMeta) and each slide on request
// (getSlide → 'slide'), so a deck with many large pictures is never sent at once.
//
// A slide is built once in POINTS (CSS `pt`: pptxtojson's text HTML uses pt font sizes) as absolutely positioned
// elements, then scaled with a CSS transform: zooming only changes the scale factor. Thumbnails use the same builder.
//   - text / shape HTML: sanitize() (DOCX policy: file: links kept for openLink), &nbsp; → spaces so text wraps;
//   - shapes: inline SVG in points; pptxtojson's preset / custom `path` (scaled from `pathViewBox`), own geometry for
//     the common presets when it is missing, rect otherwise; lines and connectors with head / tail ends;
//   - fills: colour, gradient, picture, pattern (≈ a colour); borders with width and dash; rotation and flips;
//   - images (crop, shape clip, border), tables (merges, borders, fills), groups, SmartArt drawings, equations;
//   - charts: lazy import('echarts') (bar/column, line, area, pie, doughnut, scatter); other kinds → a labelled
//     placeholder with the data; media → a placeholder (never played or embedded).
// Links: a link to another slide of the deck (`ppt/slides/slideN.xml`) jumps there; anything else → openLink.

/** @typedef {import('../src/renderers/pptx').PptxDeckMeta} PptxDeckMeta */
/** @typedef {import('../src/renderers/pptx').PptxSlideInfo} PptxSlideInfo */
/** @typedef {import('../src/renderers/pptx').PptxSlide} PptxSlide */
/** @typedef {Extract<HostMessage, { type: 'init', kind: 'pptx' }>} PptxInitMessage */
/** @typedef {Extract<HostMessage, { type: 'slide' }>} PptxSlideMessage */
/**
 * A slide element as the host sends it (PptxElement: pptxtojson objects, normalised). Untrusted data: every field is
 * checked where it is used.
 * @typedef {Record<string, any>} PptxEl
 */
/** Box of an element in its parent's coordinates (points), after the parent group's flips. */
/** @typedef {{ left: number, top: number, width: number, height: number, rotate: number, flipH: boolean, flipV: boolean }} PptxPlace */
/** A flipped group mirrors its children's boxes (their text is not mirrored, as in PowerPoint). */
/** @typedef {{ w: number, h: number, flipH: boolean, flipV: boolean }} PptxMirror */
/** @typedef {{ el: PptxEl, host: HTMLElement, kind: string, width: number, height: number, dark: boolean }} PptxChartJob */
/**
 * @typedef {object} PptxBuildContext
 * @property {number} index slide index (for log messages)
 * @property {boolean} thumb building a thumbnail: no charts, no links, lighter placeholders
 * @property {boolean} dark the slide background is dark (chart text colours)
 * @property {PptxChartJob[]} charts charts to draw once the slide is in the document
 * @property {boolean} failed an element could not be drawn (logged once per slide)
 */
/**
 * @typedef {object} PptxDom
 * @property {HTMLElement} app
 * @property {HTMLInputElement} pageInput
 * @property {HTMLElement} pageTotal
 * @property {HTMLElement} title
 * @property {HTMLElement} hiddenBadge
 * @property {HTMLButtonElement} thumbsBtn
 * @property {HTMLButtonElement} prevBtn
 * @property {HTMLButtonElement} nextBtn
 * @property {HTMLButtonElement} zoomOutBtn
 * @property {HTMLButtonElement} zoomInBtn
 * @property {HTMLElement} zoomLabel
 * @property {HTMLButtonElement} fitBtn
 * @property {HTMLButtonElement} notesBtn
 * @property {HTMLElement} thumbs scroller of the thumbnail strip (listbox)
 * @property {HTMLElement} thumbsInner full-height sizer the visible thumbnails are positioned in
 * @property {HTMLElement} main the slide and its notes
 * @property {HTMLElement} stage scroller of the main slide
 * @property {HTMLElement} frame box of the scaled slide
 * @property {HTMLElement | null} slideEl the slide in the frame (or its loading placeholder)
 * @property {number} slideIndex index the frame shows (-1: loading placeholder)
 * @property {HTMLElement} notes
 * @property {HTMLElement} notesBody
 * @property {HTMLElement} live polite announcement of the current slide
 */

/** Persisted view state (vscode.setState): { slide, zoom: 'fit' | number, notes, thumbs }. */
const PPTX_STATE_KEY = 'pptxView';
/** CSS pixels per point (1pt = 1/72in, 1px = 1/96in). */
const PPTX_PX_PER_PT = 4 / 3;
const PPTX_ZOOM_STEPS = [0.1, 0.25, 0.33, 0.5, 0.67, 0.75, 0.9, 1, 1.1, 1.25, 1.5, 1.75, 2, 2.5, 3, 4];
const PPTX_MIN_ZOOM = PPTX_ZOOM_STEPS[0];
const PPTX_MAX_ZOOM = PPTX_ZOOM_STEPS[PPTX_ZOOM_STEPS.length - 1];
/** Width of a thumbnail picture (px) and the vertical space around it in the strip. */
const PPTX_THUMB_WIDTH = 152;
const PPTX_THUMB_GAP = 12;
const PPTX_THUMB_OVERSCAN = 3;
/** getSlide requests in flight at once (the host answers in order; the current slide may jump the queue). */
const PPTX_MAX_IN_FLIGHT = 3;
/** Slides kept in memory (pictures are data: URIs, so a slide can be large). */
const PPTX_SLIDE_CACHE_SIZE = 24;
/** Default text insets of PowerPoint (0.1in left/right, 0.05in top/bottom), in points. */
const PPTX_DEFAULT_INSET = Object.freeze({ l: 7.2, t: 3.6, r: 7.2, b: 3.6 });
const PPTX_SVG_NS = 'http://www.w3.org/2000/svg';
/** Office 2023 theme accents: chart colours when neither the chart nor the deck has any. */
const PPTX_DEFAULT_PALETTE = ['#156082', '#E97132', '#196B24', '#0F9ED5', '#A02B93', '#4EA72E'];
const PPTX_SANS_FALLBACK = 'Calibri, Carlito, "Segoe UI", Arial, sans-serif';
const PPTX_SERIF_FALLBACK = 'Cambria, Caladea, "Times New Roman", serif';
const PPTX_MONO_FALLBACK = 'Consolas, "Courier New", monospace';

/** Presets whose holes are sub-paths drawn in the same direction as the outline (filled even-odd). */
const PPTX_EVENODD_TYPES = new Set(['donut', 'noSmoking', 'frame']);

/** Presets drawn with the viewer's own geometry (pptxPresetPath) rather than pptxtojson's path. */
const PPTX_OWN_PRESETS = new Set([
  'rect',
  'roundRect',
  'ellipse',
  'triangle',
  'rtTriangle',
  'diamond',
  'parallelogram',
  'trapezoid',
  'pentagon',
  'hexagon',
  'octagon',
  'chevron',
  'homePlate',
  'rightArrow',
  'leftArrow',
  'upArrow',
  'downArrow',
  'wedgeRectCallout',
  'wedgeRoundRectCallout',
  'wedgeEllipseCallout',
]);

/** In-between stops per gradient segment, so the browser's sRGB blend follows PowerPoint's linear-light blend. */
const PPTX_GRADIENT_STEPS = 8;

/** Line-like presets: drawn as open paths with their own geometry (head / tail ends, never filled). */
const PPTX_LINE_TYPES = new Set([
  'line',
  'straightConnector1',
  'bentConnector2',
  'bentConnector3',
  'bentConnector4',
  'bentConnector5',
  'curvedConnector2',
  'curvedConnector3',
  'curvedConnector4',
  'curvedConnector5',
]);

/**
 * pptxtojson's dash patterns (one per DrawingML prstDash) → PowerPoint's own pattern in multiples of the line width.
 * Unknown patterns are used as they are, also scaled by the width.
 * @type {Record<string, number[]>}
 */
const PPTX_DASHES = {
  '5': [4, 3], // dash
  '5, 5, 1, 5': [4, 3, 1, 3], // dashDot
  '1, 5': [1, 3], // dot
  '10, 5': [8, 3], // lgDash
  '10, 5, 1, 5': [8, 3, 1, 3], // lgDashDot
  '10, 5, 1, 5, 1, 5': [8, 3, 1, 3, 1, 3], // lgDashDotDot
  '5, 2': [3, 1], // sysDash
  '5, 2, 1, 5': [3, 1, 1, 1], // sysDashDot
  '5, 2, 1, 5, 1, 5': [3, 1, 1, 1, 1, 1], // sysDashDotDot
  '2, 5': [1, 1], // sysDot
};

/** Arrowhead length / width in multiples of the line width (DrawingML sm / med / lg). */
/** @type {Record<string, number>} */
const PPTX_END_SIZES = { sm: 2, med: 3, lg: 5 };

/** @type {Record<string, string>} */
const PPTX_CHART_NAMES = {
  barChart: 'Bar chart',
  bar3DChart: '3-D bar chart',
  lineChart: 'Line chart',
  line3DChart: '3-D line chart',
  areaChart: 'Area chart',
  area3DChart: '3-D area chart',
  pieChart: 'Pie chart',
  pie3DChart: '3-D pie chart',
  doughnutChart: 'Doughnut chart',
  scatterChart: 'Scatter chart',
  bubbleChart: 'Bubble chart',
  radarChart: 'Radar chart',
  surfaceChart: 'Surface chart',
  surface3DChart: '3-D surface chart',
  stockChart: 'Stock chart',
};

/** Icons of this view (trusted, static markup). */
const PPTX_ICONS = {
  thumbnails:
    '<svg viewBox="0 0 16 16" width="16" height="16"><rect x="1.5" y="2.5" width="13" height="11" rx="1" fill="none" stroke="currentColor" stroke-width="1.5"/><path d="M5.5 2.5v11" stroke="currentColor" stroke-width="1.5"/><path d="M2.8 4.8h1.5M2.8 7h1.5M2.8 9.2h1.5" stroke="currentColor" stroke-width="1.5"/></svg>',
  fit: '<svg viewBox="0 0 16 16" width="16" height="16"><path d="M2 5.5V2h3.5M10.5 2H14v3.5M14 10.5V14h-3.5M5.5 14H2v-3.5" fill="none" stroke="currentColor" stroke-width="1.5"/><rect x="5" y="5.5" width="6" height="5" fill="none" stroke="currentColor" stroke-width="1.5"/></svg>',
  notes:
    '<svg viewBox="0 0 16 16" width="16" height="16"><rect x="2.5" y="1.5" width="11" height="13" rx="1" fill="none" stroke="currentColor" stroke-width="1.5"/><path d="M5 5h6M5 7.8h6M5 10.6h4" stroke="currentColor" stroke-width="1.5" stroke-linecap="round"/></svg>',
  film: '<svg viewBox="0 0 16 16" width="16" height="16"><rect x="1.5" y="3" width="13" height="10" rx="1.2" fill="none" stroke="currentColor" stroke-width="1.1"/><path d="M6.5 5.8v4.4L10.3 8z" fill="currentColor"/></svg>',
  speaker:
    '<svg viewBox="0 0 16 16" width="16" height="16"><path d="M2.5 6h2.3L8 3.3v9.4L4.8 10H2.5z" fill="none" stroke="currentColor" stroke-width="1.1" stroke-linejoin="round"/><path d="M10.4 5.6a3.4 3.4 0 0 1 0 4.8M12 4a5.6 5.6 0 0 1 0 8" fill="none" stroke="currentColor" stroke-width="1.1" stroke-linecap="round"/></svg>',
  chart:
    '<svg viewBox="0 0 16 16" width="16" height="16"><path d="M2 14h12" stroke="currentColor" stroke-width="1.1"/><path d="M3.5 13V8.5h2.2V13M7 13V4h2.2v9M10.5 13V6.5h2.2V13" fill="none" stroke="currentColor" stroke-width="1.1"/></svg>',
};

/** Ids of getSlide requests: never reused, so a late reply for an earlier deck (before a reload) matches nothing. */
let pptxNextReqId = 1;
/** Counter for ids inside the slide SVGs (gradients, clip paths, markers): unique in the whole page. */
let pptxUid = 0;
/** @type {Promise<typeof import('echarts')> | null} */
let pptxEchartsPromise = null;

const pptxState = {
  /** @type {PptxDeckMeta | null} */
  deck: null,
  fileName: '',
  current: 0,
  /** @type {'fit' | number} */
  zoom: /** @type {'fit' | number} */ ('fit'),
  /** Scale actually applied (fit resolved), 1 = 100 %. */
  scale: 1,
  notesOpen: false,
  /** The user's choice in a wide panel (saved); in a narrow one see wireSidePanel. */
  thumbsOpen: true,
  /** @type {Map<number, number>} reqId → slide index of the getSlide requests in flight */
  inFlight: new Map(),
  /** @type {Set<number>} slide indexes in flight */
  requested: new Set(),
  /** @type {number[]} slides to fetch first (the current one) */
  urgent: [],
  /** @type {number[]} slides to fetch when nothing is urgent (neighbours, visible thumbnails) */
  background: [],
  /** @type {Map<number, PptxSlide>} LRU: the most recently used slide last */
  cache: new Map(),
  /** @type {PptxDom | null} */
  dom: null,
  /** @type {import('echarts').EChartsType[]} charts drawn on the main slide */
  charts: [],
  /** Increments with every main-slide build; a chart job of an older build is dropped. */
  renderToken: 0,
  /** @type {Map<number, HTMLElement>} thumbnail items currently in the strip */
  thumbItems: new Map(),
  thumbItemHeight: 100,
  thumbScale: 0.1,
};

/**
 * `init` for kind 'pptx'.
 * @param {PptxInitMessage} msg
 */
function showPptx(msg) {
  try {
    const deck = pptxCheckDeck(msg.deck);
    const saved = pptxReadState();
    const s = pptxState;
    s.deck = deck;
    s.fileName = typeof msg.fileName === 'string' ? msg.fileName : '';
    s.current = clamp(saved.slide ?? 0, 0, Math.max(0, deck.slideCount - 1));
    s.zoom = saved.zoom ?? 'fit';
    s.notesOpen = saved.notes ?? deck.slides.some((info) => info.hasNotes);
    s.thumbsOpen = saved.thumbs ?? (sideFloats() || root.clientWidth >= 560);
    s.inFlight = new Map();
    s.requested = new Set();
    s.urgent = [];
    s.background = [];
    s.cache = new Map();
    s.charts = [];
    s.thumbItems = new Map();
    s.renderToken++;

    const dom = pptxBuildApp(msg, deck);
    s.dom = dom;
    onDispose(() => {
      pptxDisposeCharts();
      s.renderToken++;
      s.deck = null;
      s.dom = null;
      s.cache = new Map();
      s.thumbItems = new Map();
      s.inFlight = new Map();
      s.requested = new Set();
      s.urgent = [];
      s.background = [];
    });
    root.replaceChildren(dom.app);
    pptxWireEvents(dom);

    if (deck.slideCount === 0) {
      dom.thumbs.hidden = true;
      dom.notes.hidden = true;
      for (const btn of [dom.thumbsBtn, dom.notesBtn, dom.fitBtn]) btn.disabled = true;
      dom.pageInput.disabled = true;
      s.thumbsOpen = false;
      s.notesOpen = false;
      dom.stage.replaceChildren(buildEmpty('This presentation is empty', 'It has no slides to show.'));
      pptxUpdateChrome();
      return;
    }
    pptxApplyZoom();
    pptxRenderThumbs();
    pptxShowSlide(s.current, false);
    dom.app.focus({ preventScroll: true });
  } catch (err) {
    mdFail(err, 'Could not display the presentation.', false);
  }
}

/**
 * Reply to getSlide. Replies the view no longer waits for (another deck, a disposed view) are dropped.
 * @param {PptxSlideMessage} msg
 */
function onSlide(msg) {
  const s = pptxState;
  const index = s.inFlight.get(msg.reqId);
  if (index === undefined || !s.deck || !s.dom) {
    log('info', `Ignored a stale 'slide' reply (request ${String(msg.reqId)}).`);
    return;
  }
  s.inFlight.delete(msg.reqId);
  s.requested.delete(index);
  const slide = msg.slide;
  if (msg.index !== index || !slide || typeof slide !== 'object' || !Array.isArray(slide.elements)) {
    logError(`Ignored a malformed 'slide' reply for slide ${index + 1}`);
    pptxPump();
    return;
  }
  pptxCacheSlide(index, slide);
  if (index === s.current) pptxRenderMain();
  const item = s.thumbItems.get(index);
  if (item && !item.dataset.loaded) pptxFillThumb(item, slide, index);
  pptxPump();
}

// ----- PPTX: DECK & STATE -----

/**
 * The deck outline with defaults for anything missing or malformed (sizes in points).
 * @param {unknown} value
 * @returns {PptxDeckMeta}
 */
function pptxCheckDeck(value) {
  const deck = /** @type {Record<string, any>} */ (value && typeof value === 'object' ? value : {});
  let width = pptxNum(deck.width);
  let height = pptxNum(deck.height);
  if (!(width > 0 && height > 0)) {
    log('warn', 'The presentation has no valid slide size; using 16:9.');
    width = 960;
    height = 540;
  }
  const count = Number.isInteger(deck.slideCount) && deck.slideCount >= 0 ? deck.slideCount : Array.isArray(deck.slides) ? deck.slides.length : 0;
  const infos = Array.isArray(deck.slides) ? deck.slides : [];
  /** @type {PptxSlideInfo[]} */
  const slides = [];
  for (let i = 0; i < count; i++) {
    const info = infos[i] && typeof infos[i] === 'object' ? infos[i] : {};
    slides.push({
      index: i,
      title: typeof info.title === 'string' ? info.title : '',
      hidden: info.hidden === true,
      hasNotes: info.hasNotes === true,
      ...(typeof info.part === 'string' ? { part: info.part } : {}),
    });
  }
  return {
    width,
    height,
    slideCount: count,
    slides,
    themeColors: Array.isArray(deck.themeColors) ? deck.themeColors.filter((c) => typeof c === 'string') : [],
    fonts: Array.isArray(deck.fonts) ? deck.fonts.filter((f) => typeof f === 'string') : [],
    lossy: Array.isArray(deck.lossy) ? deck.lossy.filter((f) => typeof f === 'string') : [],
  };
}

/**
 * The persisted view state, each field checked.
 * @returns {{ slide?: number, zoom?: 'fit' | number, notes?: boolean, thumbs?: boolean }}
 */
function pptxReadState() {
  try {
    const value = getStateKey(PPTX_STATE_KEY);
    if (!value || typeof value !== 'object') return {};
    /** @type {{ slide?: number, zoom?: 'fit' | number, notes?: boolean, thumbs?: boolean }} */
    const out = {};
    if (Number.isInteger(value.slide) && value.slide >= 0) out.slide = value.slide;
    if (value.zoom === 'fit') out.zoom = 'fit';
    else if (typeof value.zoom === 'number' && Number.isFinite(value.zoom)) out.zoom = clamp(value.zoom, PPTX_MIN_ZOOM, PPTX_MAX_ZOOM);
    if (typeof value.notes === 'boolean') out.notes = value.notes;
    if (typeof value.thumbs === 'boolean') out.thumbs = value.thumbs;
    return out;
  } catch {
    return {};
  }
}

function pptxSaveState() {
  const s = pptxState;
  if (!s.deck) return;
  try {
    setStateKey(PPTX_STATE_KEY, { slide: s.current, zoom: s.zoom, notes: s.notesOpen, thumbs: s.thumbsOpen });
  } catch (err) {
    logError('Could not save the presentation view state', err);
  }
}

// ----- PPTX: SLIDE REQUESTS -----

/**
 * Asks the host for a slide unless it is cached or already on its way.
 * @param {number} index
 * @param {boolean} urgent the slide on screen: fetched before thumbnails and neighbours
 */
function pptxRequest(index, urgent) {
  const s = pptxState;
  if (!s.deck || !Number.isInteger(index) || index < 0 || index >= s.deck.slideCount) return;
  if (s.cache.has(index) || s.requested.has(index)) return;
  if (urgent) {
    s.urgent = [index, ...s.urgent.filter((i) => i !== index)];
    s.background = s.background.filter((i) => i !== index);
  } else if (!s.urgent.includes(index) && !s.background.includes(index)) {
    s.background.push(index);
  }
  pptxPump();
}

/**
 * Replaces the background queue: the current slide's neighbours, then the visible thumbnails still missing.
 * @param {number[]} thumbs
 */
function pptxWantBackground(thumbs) {
  const s = pptxState;
  if (!s.deck) return;
  const want = [s.current + 1, s.current - 1, ...thumbs];
  /** @type {number[]} */
  const queue = [];
  for (const i of want) {
    if (i < 0 || i >= s.deck.slideCount || s.cache.has(i) || s.requested.has(i) || queue.includes(i) || s.urgent.includes(i)) continue;
    queue.push(i);
  }
  s.background = queue;
  pptxPump();
}

function pptxPump() {
  const s = pptxState;
  if (!s.deck) return;
  // The slide on screen may use two extra slots, so it never waits behind a screenful of thumbnails.
  while (s.inFlight.size < PPTX_MAX_IN_FLIGHT || (s.urgent.length > 0 && s.inFlight.size < PPTX_MAX_IN_FLIGHT + 2)) {
    const index = s.urgent.length > 0 ? s.urgent.shift() : s.background.shift();
    if (index === undefined) break;
    if (s.cache.has(index) || s.requested.has(index)) continue;
    const reqId = pptxNextReqId++;
    s.inFlight.set(reqId, index);
    s.requested.add(index);
    post({ type: 'getSlide', reqId, index });
  }
}

/**
 * @param {number} index
 * @param {PptxSlide} slide
 */
function pptxCacheSlide(index, slide) {
  const cache = pptxState.cache;
  cache.delete(index);
  cache.set(index, slide);
  for (const key of cache.keys()) {
    if (cache.size <= PPTX_SLIDE_CACHE_SIZE) break;
    if (key !== pptxState.current) cache.delete(key);
  }
}

/**
 * Cached slide, marked as recently used.
 * @param {number} index
 * @returns {PptxSlide | undefined}
 */
function pptxCachedSlide(index) {
  const slide = pptxState.cache.get(index);
  if (slide) pptxCacheSlide(index, slide);
  return slide;
}

// ----- PPTX: VIEW CHROME -----

/**
 * @param {PptxInitMessage} msg
 * @param {PptxDeckMeta} deck
 * @returns {PptxDom}
 */
function pptxBuildApp(msg, deck) {
  const s = pptxState;
  /**
   * @param {string} markup
   * @param {string} label
   * @param {() => void} onclick
   */
  const button = (markup, label, onclick) =>
    /** @type {HTMLButtonElement} */ (h('button', { class: 'fv-icon-btn', type: 'button', title: label, 'aria-label': label, onclick }, icon(markup)));

  const thumbsBtn = button(PPTX_ICONS.thumbnails, 'Slide thumbnails', () => pptxToggleThumbs());
  const prevBtn = button(ICONS.chevronLeft, 'Previous slide (Left Arrow / Page Up)', () => pptxGoTo(pptxState.current - 1));
  const nextBtn = button(ICONS.chevronRight, 'Next slide (Right Arrow / Page Down)', () => pptxGoTo(pptxState.current + 1));
  const pageInput = /** @type {HTMLInputElement} */ (
    h('input', {
      class: 'pptx-page-input fv-field',
      type: 'text',
      inputmode: 'numeric',
      autocomplete: 'off',
      spellcheck: 'false',
      'aria-label': 'Slide number',
      title: 'Go to slide (Enter)',
    })
  );
  const pageTotal = h('span', { class: 'pptx-page-total' }, `of ${deck.slideCount}`);
  const title = h('span', { class: 'pptx-title' });
  const hiddenBadge = h('span', { class: 'pptx-hidden-badge', hidden: true, title: 'This slide is hidden in the slide show' }, icon(ICONS.eyeClosed), h('span', null, 'Hidden'));
  const zoomOutBtn = button(ICONS.minus, `Zoom out (${IS_MAC ? 'Cmd' : 'Ctrl'}+-)`, () => pptxZoomBy(-1));
  const zoomInBtn = button(ICONS.plus, `Zoom in (${IS_MAC ? 'Cmd' : 'Ctrl'}+=)`, () => pptxZoomBy(1));
  const zoomLabel = h('span', { class: 'pptx-zoom-label', title: 'Zoom' }, '100%');
  for (const btn of [zoomOutBtn, zoomInBtn]) btn.classList.add('fv-zoom-btn');
  const fitBtn = button(PPTX_ICONS.fit, `Fit slide to window (${IS_MAC ? 'Cmd' : 'Ctrl'}+0)`, () => pptxSetZoom('fit'));
  const notesBtn = button(PPTX_ICONS.notes, 'Speaker notes', () => pptxToggleNotes());
  notesBtn.classList.add('fv-overflow');

  const toolbar = h(
    'div',
    { class: 'pptx-toolbar fv-bar', role: 'toolbar', 'aria-label': 'Presentation' },
    thumbsBtn,
    h('span', { class: 'pptx-group-slides fv-group', role: 'group', 'aria-label': 'Slides' }, prevBtn, nextBtn, pageInput, pageTotal),
    h('span', { class: 'pptx-title-wrap' }, title, hiddenBadge),
    h('span', { class: 'fv-group fv-overflow', role: 'group', 'aria-label': 'Zoom' }, zoomOutBtn, zoomLabel, zoomInBtn, fitBtn),
    notesBtn,
    buildMoreButton(() => toolbar),
  );

  const thumbsInner = h('div', { class: 'pptx-thumbs-inner' });
  const thumbs = h('div', { class: 'pptx-thumbs fv-side', role: 'listbox', tabindex: '0', 'aria-label': 'Slides' }, thumbsInner);
  const frame = h('div', { class: 'pptx-frame' });
  const stage = h('div', { class: 'pptx-stage', role: 'region', 'aria-label': 'Slide' }, frame);
  const notesBody = h('div', { class: 'pptx-notes-body', tabindex: '0', 'aria-label': 'Speaker notes' });
  const notes = h('div', { class: 'pptx-notes', role: 'region', 'aria-label': 'Speaker notes' }, h('div', { class: 'pptx-notes-title' }, 'Notes'), notesBody);
  const main = h('div', { class: 'pptx-main' }, stage, notes);
  const live = h('span', { class: 'fv-sr-only', 'aria-live': 'polite' });
  const app = h(
    'div',
    { class: 'pptx-app', tabindex: '-1', 'aria-label': msg.fileName || null },
    msg.banner ? buildBanner(String(msg.banner), null) : null,
    toolbar,
    h('div', { class: 'pptx-body' }, thumbs, main),
    live,
  );

  // Thumbnail metrics: the picture keeps the slide's aspect ratio (very tall or wide slides are bounded).
  const thumbHeight = clamp(Math.round((PPTX_THUMB_WIDTH * deck.height) / deck.width), 24, 400);
  s.thumbScale = Math.min(PPTX_THUMB_WIDTH / (deck.width * PPTX_PX_PER_PT), thumbHeight / (deck.height * PPTX_PX_PER_PT));
  s.thumbItemHeight = thumbHeight + PPTX_THUMB_GAP;
  thumbsInner.style.height = `${deck.slideCount * s.thumbItemHeight + PPTX_THUMB_GAP}px`;
  thumbs.style.setProperty('--pptx-thumb-w', `${PPTX_THUMB_WIDTH}px`);
  thumbs.style.setProperty('--pptx-thumb-h', `${thumbHeight}px`);
  thumbs.hidden = sideFloats() || !s.thumbsOpen;
  notes.hidden = !s.notesOpen;

  return {
    app,
    pageInput,
    pageTotal,
    title,
    hiddenBadge,
    thumbsBtn,
    prevBtn,
    nextBtn,
    zoomOutBtn,
    zoomInBtn,
    zoomLabel,
    fitBtn,
    notesBtn,
    thumbs,
    thumbsInner,
    main,
    stage,
    frame,
    slideEl: null,
    slideIndex: -1,
    notes,
    notesBody,
    live,
  };
}

/** @param {PptxDom} dom */
function pptxWireEvents(dom) {
  listen(document, 'keydown', pptxOnKeyDown);
  listen(dom.stage, 'click', pptxOnStageClick);
  listen(dom.stage, 'auxclick', pptxOnStageClick);
  listen(dom.stage, 'wheel', pptxOnWheel, { passive: false });
  listen(dom.thumbs, 'click', pptxOnThumbClick);
  wireSidePanel(dom.thumbs, dom.thumbsBtn, dom.main, pptxShowThumbs, () => pptxState.thumbsOpen);
  let thumbFrame = 0;
  listen(dom.thumbs, 'scroll', () => {
    if (thumbFrame) return;
    thumbFrame = requestAnimationFrame(() => {
      thumbFrame = 0;
      pptxRenderThumbs();
    });
  });
  onDispose(() => cancelAnimationFrame(thumbFrame));

  listen(dom.pageInput, 'keydown', (/** @type {KeyboardEvent} */ event) => {
    if (event.key === 'Enter') {
      event.preventDefault();
      const n = Number.parseInt(dom.pageInput.value.trim(), 10);
      if (Number.isInteger(n) && pptxState.deck && n >= 1 && n <= pptxState.deck.slideCount) pptxGoTo(n - 1);
      else pptxUpdateChrome();
      dom.pageInput.select();
    } else if (event.key === 'Escape') {
      event.preventDefault();
      pptxUpdateChrome();
      dom.app.focus({ preventScroll: true });
    }
  });
  listen(dom.pageInput, 'focus', () => dom.pageInput.select());
  listen(dom.pageInput, 'blur', () => pptxUpdateChrome());

  // Fit follows the panel size; the thumbnail strip renders what became visible.
  let resizeFrame = 0;
  const observer = new ResizeObserver(() => {
    if (resizeFrame) return;
    resizeFrame = requestAnimationFrame(() => {
      resizeFrame = 0;
      if (pptxState.zoom === 'fit') pptxApplyZoom();
      pptxRenderThumbs();
    });
  });
  observer.observe(dom.stage);
  observer.observe(dom.thumbs);
  onDispose(() => {
    observer.disconnect();
    cancelAnimationFrame(resizeFrame);
  });
}

/** Toolbar, notes and announcements for the current slide. */
function pptxUpdateChrome() {
  const s = pptxState;
  const dom = s.dom;
  if (!dom || !s.deck) return;
  const count = s.deck.slideCount;
  const info = s.deck.slides[s.current];
  if (document.activeElement !== dom.pageInput) dom.pageInput.value = count ? String(s.current + 1) : '0';
  dom.pageInput.size = Math.max(2, String(count).length);
  dom.prevBtn.disabled = count === 0 || s.current <= 0;
  dom.nextBtn.disabled = count === 0 || s.current >= count - 1;
  const title = info ? info.title.trim() || `Slide ${s.current + 1}` : '';
  dom.title.textContent = title;
  dom.title.title = title;
  dom.hiddenBadge.hidden = !info?.hidden;
  dom.thumbsBtn.setAttribute('aria-pressed', String(!dom.thumbs.hidden));
  dom.notesBtn.setAttribute('aria-pressed', String(s.notesOpen));
  dom.stage.setAttribute('aria-label', count ? `Slide ${s.current + 1} of ${count}` : 'Slide');
}

/**
 * Speaker notes of the current slide ('' while it loads).
 * @param {PptxSlide | undefined} slide
 */
function pptxUpdateNotes(slide) {
  const dom = pptxState.dom;
  if (!dom) return;
  const text = slide && typeof slide.notes === 'string' ? slide.notes.replace(/\s+$/, '') : '';
  dom.notesBody.classList.toggle('pptx-notes-empty', !!slide && !text);
  dom.notesBody.textContent = slide ? text || 'No speaker notes.' : '';
}

/**
 * @param {number} index
 */
function pptxGoTo(index) {
  const s = pptxState;
  if (!s.deck || s.deck.slideCount === 0) return;
  const target = clamp(Math.trunc(index), 0, s.deck.slideCount - 1);
  if (target === s.current && s.dom?.slideIndex === target) return;
  pptxShowSlide(target, true);
}

/**
 * Makes `index` the current slide: toolbar, main slide (requested if needed), thumbnail selection, state.
 * @param {number} index
 * @param {boolean} announce tell screen readers (user navigation)
 */
function pptxShowSlide(index, announce) {
  const s = pptxState;
  const dom = s.dom;
  if (!dom || !s.deck) return;
  s.current = index;
  pptxUpdateChrome();
  pptxSaveState();
  pptxRenderMain();
  pptxSyncThumbSelection(true);
  if (announce) {
    const info = s.deck.slides[index];
    dom.live.textContent = `Slide ${index + 1} of ${s.deck.slideCount}${info?.title ? `: ${info.title}` : ''}${info?.hidden ? ' (hidden)' : ''}`;
  }
}

/** Draws the current slide into the frame, or a loading page while it is fetched. */
function pptxRenderMain() {
  const s = pptxState;
  const dom = s.dom;
  if (!dom || !s.deck) return;
  const index = s.current;
  const slide = pptxCachedSlide(index);
  if (!slide) {
    if (dom.slideIndex !== -1 || !dom.slideEl) {
      pptxDisposeCharts();
      s.renderToken++;
      const blank = pptxBlankSlide(s.deck);
      blank.classList.add('pptx-loading');
      blank.setAttribute('aria-busy', 'true');
      dom.frame.replaceChildren(blank);
      dom.slideEl = blank;
      dom.slideIndex = -1;
      pptxApplyZoom();
    }
    pptxUpdateNotes(undefined);
    pptxRequest(index, true);
    return;
  }
  if (dom.slideIndex === index && dom.slideEl) return;

  pptxDisposeCharts();
  const token = ++s.renderToken;
  /** @type {PptxBuildContext} */
  const ctx = { index, thumb: false, dark: pptxIsDarkFill(slide.background), charts: [], failed: false };
  const el = pptxBuildSlide(slide, ctx);
  dom.frame.replaceChildren(el);
  dom.slideEl = el;
  dom.slideIndex = index;
  pptxApplyZoom();
  pptxUpdateNotes(slide);
  if (ctx.charts.length) void pptxRunCharts(ctx.charts, () => token === s.renderToken);
  pptxWantBackground(pptxMissingThumbs());
}

function pptxDisposeCharts() {
  const charts = pptxState.charts;
  pptxState.charts = [];
  for (const chart of charts) {
    try {
      chart.dispose();
    } catch (err) {
      logError('Could not dispose a chart', err);
    }
  }
}

function pptxToggleNotes() {
  const s = pptxState;
  if (!s.dom) return;
  s.notesOpen = !s.notesOpen;
  s.dom.notes.hidden = !s.notesOpen;
  pptxUpdateChrome();
  pptxSaveState();
  if (s.zoom === 'fit') pptxApplyZoom();
}

function pptxToggleThumbs() {
  const s = pptxState;
  if (!s.dom) return;
  const open = Boolean(s.dom.thumbs.hidden);
  if (!sideFloats()) {
    s.thumbsOpen = open;
    pptxSaveState();
  }
  pptxShowThumbs(open);
}

/** @param {boolean} open */
function pptxShowThumbs(open) {
  const s = pptxState;
  const dom = s.dom;
  if (!dom || !s.deck?.slideCount) return;
  if (!open && dom.thumbs.contains(document.activeElement)) dom.app.focus({ preventScroll: true });
  dom.thumbs.hidden = !open;
  pptxUpdateChrome();
  if (s.zoom === 'fit') pptxApplyZoom();
  pptxRenderThumbs();
  pptxSyncThumbSelection(true);
}

// ----- PPTX: ZOOM -----

/** Sizes the frame and scales the slide for the current zoom ('fit': as large as the stage allows). */
function pptxApplyZoom() {
  const s = pptxState;
  const dom = s.dom;
  if (!dom || !s.deck) return;
  const slideW = s.deck.width * PPTX_PX_PER_PT;
  const slideH = s.deck.height * PPTX_PX_PER_PT;
  let scale;
  if (s.zoom === 'fit') {
    const style = getComputedStyle(dom.stage);
    const availW = dom.stage.clientWidth - (parseFloat(style.paddingLeft) || 0) - (parseFloat(style.paddingRight) || 0);
    const availH = dom.stage.clientHeight - (parseFloat(style.paddingTop) || 0) - (parseFloat(style.paddingBottom) || 0);
    scale = Math.min(availW / slideW, availH / slideH);
    if (!(scale > 0)) scale = s.scale > 0 ? s.scale : 1; // not laid out yet (hidden panel)
    scale = clamp(scale, 0.02, PPTX_MAX_ZOOM);
  } else {
    scale = clamp(s.zoom, PPTX_MIN_ZOOM, PPTX_MAX_ZOOM);
  }
  s.scale = scale;
  // Floor: a fitted slide must never be a fraction of a pixel too large (scroll bars would appear and re-fit).
  dom.frame.style.width = `${Math.max(1, Math.floor(slideW * scale))}px`;
  dom.frame.style.height = `${Math.max(1, Math.floor(slideH * scale))}px`;
  if (dom.slideEl) dom.slideEl.style.transform = `scale(${scale})`;
  dom.zoomLabel.textContent = `${Math.round(scale * 100)}%`;
  dom.fitBtn.dataset.value = dom.zoomLabel.textContent;
  dom.fitBtn.setAttribute('aria-pressed', String(s.zoom === 'fit'));
  dom.zoomOutBtn.disabled = s.deck.slideCount === 0 || scale <= PPTX_MIN_ZOOM + 1e-6;
  dom.zoomInBtn.disabled = s.deck.slideCount === 0 || scale >= PPTX_MAX_ZOOM - 1e-6;
}

/**
 * Sets the zoom, keeping the point at the centre of the stage in place.
 * @param {'fit' | number} zoom
 */
function pptxSetZoom(zoom) {
  const s = pptxState;
  const dom = s.dom;
  if (!dom) return;
  const stage = dom.stage;
  const cx = stage.scrollWidth ? (stage.scrollLeft + stage.clientWidth / 2) / stage.scrollWidth : 0.5;
  const cy = stage.scrollHeight ? (stage.scrollTop + stage.clientHeight / 2) / stage.scrollHeight : 0.5;
  s.zoom = zoom === 'fit' ? 'fit' : clamp(zoom, PPTX_MIN_ZOOM, PPTX_MAX_ZOOM);
  pptxApplyZoom();
  stage.scrollLeft = cx * stage.scrollWidth - stage.clientWidth / 2;
  stage.scrollTop = cy * stage.scrollHeight - stage.clientHeight / 2;
  pptxSaveState();
}

/** @param {number} direction 1: in, -1: out */
function pptxZoomBy(direction) {
  const current = pptxState.scale;
  const next =
    direction > 0
      ? PPTX_ZOOM_STEPS.find((z) => z > current * 1.001) ?? PPTX_MAX_ZOOM
      : [...PPTX_ZOOM_STEPS].reverse().find((z) => z < current * 0.999) ?? PPTX_MIN_ZOOM;
  pptxSetZoom(next);
}

/** @param {WheelEvent} event */
function pptxOnWheel(event) {
  if (!(IS_MAC ? event.metaKey : event.ctrlKey) || event.deltaY === 0) return;
  event.preventDefault();
  pptxZoomBy(event.deltaY < 0 ? 1 : -1);
}

// ----- PPTX: KEYBOARD & LINKS -----

/** @param {KeyboardEvent} event */
function pptxOnKeyDown(event) {
  const s = pptxState;
  const dom = s.dom;
  if (!dom || !s.deck || event.defaultPrevented) return;
  const target = event.target instanceof Element ? event.target : null;
  const mod = IS_MAC ? event.metaKey : event.ctrlKey;
  if (target && !dom.app.contains(target) && target !== document.body && !(mod && target.closest('.fv-menu'))) return;
  const editable = !!target && !!target.closest('input, textarea, select, [contenteditable="true"]');

  if (mod && !event.altKey) {
    if (event.key === '+' || event.key === '=') pptxZoomBy(1);
    else if (event.key === '-' || event.key === '_') pptxZoomBy(-1);
    else if (event.key === '0') pptxSetZoom('fit');
    else if ((event.key === 'a' || event.key === 'A') && !editable && !event.shiftKey) {
      // Select all = the text of the current slide (or of the notes when they have the focus), not the toolbar.
      const scope = target && dom.notes.contains(target) ? dom.notesBody : dom.slideEl;
      if (!scope) return;
      window.getSelection()?.selectAllChildren(scope);
    } else return;
    event.preventDefault();
    return;
  }
  if (event.altKey || event.ctrlKey || event.metaKey || editable || s.deck.slideCount === 0) return;

  // Arrows scroll a zoomed-in slide or the notes; Page Up / Page Down always change the slide.
  const inNotes = !!target && dom.notes.contains(target);
  const inThumbs = !!target && dom.thumbs.contains(target);
  const stage = dom.stage;
  const scrollsX = !inThumbs && stage.scrollWidth > stage.clientWidth + 1;
  const scrollsY = !inThumbs && stage.scrollHeight > stage.clientHeight + 1;
  let next;
  switch (event.key) {
    case 'Enter':
    case ' ':
      if (!inThumbs || !sideFloats()) return;
      event.preventDefault();
      pptxShowThumbs(false); // the arrow keys chose the slide under the strip
      return;
    case 'ArrowLeft':
      if (inNotes || scrollsX) return;
      next = s.current - 1;
      break;
    case 'ArrowRight':
      if (inNotes || scrollsX) return;
      next = s.current + 1;
      break;
    case 'ArrowUp':
      if (inNotes || scrollsY) return;
      next = s.current - 1;
      break;
    case 'ArrowDown':
      if (inNotes || scrollsY) return;
      next = s.current + 1;
      break;
    case 'PageUp':
      next = s.current - 1;
      break;
    case 'PageDown':
      next = s.current + 1;
      break;
    case 'Home':
      if (inNotes) return;
      next = 0;
      break;
    case 'End':
      if (inNotes) return;
      next = s.deck.slideCount - 1;
      break;
    default:
      return;
  }
  event.preventDefault();
  pptxGoTo(next);
}

/**
 * Links on the main slide: text links (`<a href>`) and shapes / pictures with a hyperlink.
 * @param {MouseEvent} event
 */
function pptxOnStageClick(event) {
  if (event.type === 'auxclick' && event.button !== 1) return;
  const dom = pptxState.dom;
  const target = event.target instanceof Element ? event.target : null;
  const link = target?.closest('a, [data-pptx-link]');
  if (!dom || !link || !dom.slideEl || !dom.slideEl.contains(link)) return;
  event.preventDefault();
  event.stopPropagation();
  // A drag that selected text inside the link is a selection, not a click.
  const selection = window.getSelection();
  if (selection && !selection.isCollapsed && selection.anchorNode && link.contains(selection.anchorNode)) return;
  const href = (link.getAttribute('href') ?? link.getAttribute('data-pptx-link') ?? '').trim();
  pptxFollowLink(href);
}

/**
 * `slide8.xml` / `ppt/slides/slide8.xml` (a link to another slide: its package part) → that slide;
 * `#…` → nothing; anything else → the host (openLink checks the scheme and local files).
 * @param {string} href
 */
function pptxFollowLink(href) {
  const s = pptxState;
  // A slide jump action of a text run comes as '#ppaction://hlinkshowjump?jump=…' (the sanitizer keeps '#' links).
  if (/^#ppaction:/i.test(href)) href = href.slice(1);
  if (!href || href.startsWith('#') || !s.deck) return;
  const slideRef = /(?:^|[\\/])(slide(\d+)\.xml)$/i.exec(href);
  if (slideRef && !/^[a-z][a-z0-9+.-]*:/i.test(href)) {
    const index = pptxSlideIndexOfPart(s.deck, slideRef[1], Number(slideRef[2]) - 1);
    if (index >= 0 && index < s.deck.slideCount) pptxGoTo(index);
    return;
  }
  const jump = /^ppaction:\/\/hlinkshowjump\?jump=(\w+)/i.exec(href);
  if (jump) {
    const to = jump[1].toLowerCase();
    if (to === 'nextslide') pptxGoTo(s.current + 1);
    else if (to === 'previousslide') pptxGoTo(s.current - 1);
    else if (to === 'firstslide') pptxGoTo(0);
    else if (to === 'lastslide') pptxGoTo(s.deck.slideCount - 1);
    return;
  }
  if (/^ppaction:/i.test(href)) return;
  post({ type: 'openLink', href });
}

/**
 * Deck position of the slide stored in the part named `fileName` ('slide8.xml'). The host gives each slide's part
 * (PptxSlideInfo.part) because the deck order (presentation.xml) can differ from the part numbers; without it the
 * slides are in part-number order, so `fallback` (the number - 1) is used.
 * @param {PptxDeckMeta} deck
 * @param {string} fileName
 * @param {number} fallback
 * @returns {number} -1 when no slide of the deck is stored in that part
 */
function pptxSlideIndexOfPart(deck, fileName, fallback) {
  if (!deck.slides.some((info) => typeof info.part === 'string')) return fallback;
  const name = fileName.toLowerCase();
  return deck.slides.findIndex((info) => typeof info.part === 'string' && info.part.toLowerCase().split('/').pop() === name);
}

// ----- PPTX: THUMBNAILS -----

/** Renders the thumbnails in (and near) the visible part of the strip; requests the slides they still need. */
function pptxRenderThumbs() {
  const s = pptxState;
  const dom = s.dom;
  if (!dom || !s.deck) return;
  if (dom.thumbs.hidden || s.deck.slideCount === 0) {
    for (const item of s.thumbItems.values()) item.remove();
    s.thumbItems.clear();
    pptxWantBackground([]);
    return;
  }
  const { first, last } = pptxVisibleThumbRange(PPTX_THUMB_OVERSCAN);
  for (const [i, item] of s.thumbItems) {
    if (i < first || i > last) {
      item.remove();
      s.thumbItems.delete(i);
    }
  }
  for (let i = first; i <= last; i++) {
    let item = s.thumbItems.get(i);
    if (!item) {
      item = pptxBuildThumbItem(i);
      s.thumbItems.set(i, item);
      dom.thumbsInner.appendChild(item);
    }
    if (!item.dataset.loaded) {
      const slide = s.cache.get(i);
      if (slide) pptxFillThumb(item, slide, i);
    }
  }
  pptxWantBackground(pptxMissingThumbs());
}

/**
 * @param {number} overscan extra items above and below the viewport
 * @returns {{ first: number, last: number }}
 */
function pptxVisibleThumbRange(overscan) {
  const s = pptxState;
  const dom = s.dom;
  const count = s.deck ? s.deck.slideCount : 0;
  if (!dom || count === 0) return { first: 0, last: -1 };
  const itemH = s.thumbItemHeight;
  const viewH = dom.thumbs.clientHeight || 600;
  const top = dom.thumbs.scrollTop;
  return {
    first: clamp(Math.floor(top / itemH) - overscan, 0, count - 1),
    last: clamp(Math.ceil((top + viewH) / itemH) + overscan, 0, count - 1),
  };
}

/** Visible thumbnails whose slide is not loaded yet, in screen order. */
function pptxMissingThumbs() {
  const s = pptxState;
  if (s.dom?.thumbs.hidden) return [];
  const { first, last } = pptxVisibleThumbRange(1);
  /** @type {number[]} */
  const out = [];
  for (let i = first; i <= last; i++) if (!s.cache.has(i) && !s.thumbItems.get(i)?.dataset.loaded) out.push(i);
  return out;
}

/**
 * @param {number} index
 * @returns {HTMLElement}
 */
function pptxBuildThumbItem(index) {
  const s = pptxState;
  const info = s.deck?.slides[index];
  const hidden = !!info?.hidden;
  const label = `Slide ${index + 1}${info?.title ? `: ${info.title}` : ''}${hidden ? ' (hidden)' : ''}`;
  const item = h(
    'div',
    {
      class: `pptx-thumb${hidden ? ' pptx-thumb-hidden' : ''}${index === s.current ? ' pptx-thumb-current' : ''}`,
      id: `pptx-thumb-${index}`,
      role: 'option',
      'aria-selected': String(index === s.current),
      // Only the visible part of the list is in the DOM: give each option its real position in the deck.
      'aria-posinset': String(index + 1),
      'aria-setsize': String(s.deck?.slideCount ?? 0),
      'aria-label': label,
      title: label,
      dataset: { index: String(index) },
    },
    h('span', { class: 'pptx-thumb-num', 'aria-hidden': 'true' }, String(index + 1), hidden ? icon(ICONS.eyeClosed) : null),
    h('div', { class: 'pptx-thumb-pic' }),
  );
  item.style.top = `${PPTX_THUMB_GAP + index * s.thumbItemHeight}px`;
  return item;
}

/**
 * Puts the miniature of `slide` into a thumbnail item.
 * @param {HTMLElement} item
 * @param {PptxSlide} slide
 * @param {number} index
 */
function pptxFillThumb(item, slide, index) {
  const pic = item.querySelector('.pptx-thumb-pic');
  if (!pic) return;
  /** @type {PptxBuildContext} */
  const ctx = { index, thumb: true, dark: pptxIsDarkFill(slide.background), charts: [], failed: false };
  const mini = pptxBuildSlide(slide, ctx);
  mini.setAttribute('inert', '');
  mini.setAttribute('aria-hidden', 'true');
  mini.style.transform = `scale(${pptxState.thumbScale})`;
  pic.replaceChildren(mini);
  item.dataset.loaded = '1';
}

/** @param {MouseEvent} event */
function pptxOnThumbClick(event) {
  const target = event.target instanceof Element ? event.target : null;
  const item = target?.closest('.pptx-thumb');
  if (!(item instanceof HTMLElement)) return;
  const index = Number(item.dataset.index);
  if (!Number.isInteger(index)) return;
  pptxGoTo(index);
  if (sideFloats()) pptxShowThumbs(false); // the strip lies over the slide
}

/**
 * Marks the current slide in the strip and scrolls it into view.
 * @param {boolean} reveal
 */
function pptxSyncThumbSelection(reveal) {
  const s = pptxState;
  const dom = s.dom;
  if (!dom || !s.deck) return;
  for (const [i, item] of s.thumbItems) {
    const current = i === s.current;
    item.classList.toggle('pptx-thumb-current', current);
    item.setAttribute('aria-selected', String(current));
  }
  if (s.thumbItems.has(s.current)) dom.thumbs.setAttribute('aria-activedescendant', `pptx-thumb-${s.current}`);
  else dom.thumbs.removeAttribute('aria-activedescendant');
  if (!reveal || dom.thumbs.hidden) return;
  const top = PPTX_THUMB_GAP + s.current * s.thumbItemHeight;
  const bottom = top + s.thumbItemHeight;
  const view = dom.thumbs;
  if (top - PPTX_THUMB_GAP < view.scrollTop) view.scrollTop = top - PPTX_THUMB_GAP;
  else if (bottom > view.scrollTop + view.clientHeight) view.scrollTop = bottom - view.clientHeight;
  pptxRenderThumbs();
  if (s.thumbItems.has(s.current)) dom.thumbs.setAttribute('aria-activedescendant', `pptx-thumb-${s.current}`);
}

// ----- PPTX: SLIDE -----

/**
 * White page of the deck's size (loading placeholder).
 * @param {PptxDeckMeta} deck
 */
function pptxBlankSlide(deck) {
  const el = h('div', { class: 'pptx-slide' });
  el.style.width = `${deck.width}pt`;
  el.style.height = `${deck.height}pt`;
  return el;
}

/**
 * The slide as absolutely positioned elements in points (unscaled; the caller sets the transform).
 * @param {PptxSlide} slide
 * @param {PptxBuildContext} ctx
 * @returns {HTMLElement}
 */
function pptxBuildSlide(slide, ctx) {
  const deck = /** @type {PptxDeckMeta} */ (pptxState.deck);
  const el = pptxBlankSlide(deck);
  if (ctx.dark) el.classList.add('pptx-slide-dark');
  pptxApplyBackground(el, slide.background);
  for (const item of Array.isArray(slide.elements) ? slide.elements : []) {
    const node = pptxBuildElementSafe(/** @type {PptxEl} */ (item), ctx, null);
    if (node) el.appendChild(node);
  }
  return el;
}

/**
 * @param {unknown} el
 * @param {PptxBuildContext} ctx
 * @param {PptxMirror | null} mirror
 * @returns {Element | null}
 */
function pptxBuildElementSafe(el, ctx, mirror) {
  if (!el || typeof el !== 'object') return null;
  try {
    return pptxBuildElement(/** @type {PptxEl} */ (el), ctx, mirror);
  } catch (err) {
    if (!ctx.failed) {
      ctx.failed = true;
      logError(`Could not draw an element of slide ${ctx.index + 1}`, err);
    }
    return null;
  }
}

/**
 * @param {PptxEl} el
 * @param {PptxBuildContext} ctx
 * @param {PptxMirror | null} mirror
 * @returns {Element | null}
 */
function pptxBuildElement(el, ctx, mirror) {
  switch (el.type) {
    case 'shape':
      return pptxBuildShape(el, ctx, mirror, false);
    case 'text':
      return pptxBuildShape(el, ctx, mirror, true);
    case 'image':
      return pptxBuildImage(el, ctx, mirror);
    case 'table':
      return pptxBuildTable(el, mirror);
    case 'chart':
      return pptxBuildChart(el, ctx, mirror);
    case 'group':
    case 'diagram':
      return pptxBuildGroup(el, ctx, mirror);
    case 'media':
      return pptxBuildMedia(el, ctx, mirror);
    case 'math':
      return pptxBuildMath(el, mirror);
    default:
      return null;
  }
}

/**
 * @param {PptxEl} el
 * @param {PptxMirror | null} mirror
 * @returns {PptxPlace}
 */
function pptxPlace(el, mirror) {
  let left = pptxNum(el.left);
  let top = pptxNum(el.top);
  const width = Math.max(0, pptxNum(el.width));
  const height = Math.max(0, pptxNum(el.height));
  let rotate = pptxNum(el.rotate);
  let flipH = el.isFlipH === true;
  let flipV = el.isFlipV === true;
  if (mirror?.flipH) {
    left = mirror.w - left - width;
    rotate = -rotate;
    flipH = !flipH;
  }
  if (mirror?.flipV) {
    top = mirror.h - top - height;
    rotate = -rotate;
    flipV = !flipV;
  }
  return { left, top, width, height, rotate, flipH, flipV };
}

/**
 * Positioned box of an element (rotation about its centre, like PowerPoint).
 * @param {PptxPlace} place
 * @param {string} className
 */
function pptxBox(place, className) {
  const box = h('div', { class: `pptx-el ${className}` });
  box.style.left = `${pptxR(place.left)}pt`;
  box.style.top = `${pptxR(place.top)}pt`;
  box.style.width = `${pptxR(place.width)}pt`;
  box.style.height = `${pptxR(place.height)}pt`;
  const rotate = pptxR(place.rotate % 360);
  if (rotate) box.style.transform = `rotate(${rotate}deg)`;
  return box;
}

/**
 * A shape or text box: SVG geometry (fill, outline, line ends) + its text.
 * @param {PptxEl} el
 * @param {PptxBuildContext} ctx
 * @param {PptxMirror | null} mirror
 * @param {boolean} isText pptxtojson 'text' element (a text box: rectangle geometry)
 */
function pptxBuildShape(el, ctx, mirror, isText) {
  const place = pptxPlace(el, mirror);
  const svg = pptxShapeSvg(el, place, isText);
  const text = pptxTextLayer(el, place);
  if (!svg && !text) return null;
  const box = pptxBox(place, isText ? 'pptx-textbox' : 'pptx-shape');
  if (svg) box.appendChild(svg);
  if (text) box.appendChild(text);
  const shadow = pptxShadow(el.shadow);
  if (shadow) box.style.filter = shadow;
  if (!ctx.thumb) pptxSetLink(box, el.link);
  return box;
}

/**
 * @param {Element} box
 * @param {unknown} link
 */
function pptxSetLink(box, link) {
  if (typeof link !== 'string' || !link.trim()) return;
  const href = link.trim();
  box.setAttribute('data-pptx-link', href);
  box.classList.add('pptx-has-link');
  box.setAttribute('title', href);
  // A link for the keyboard and screen readers too (like the text links): focusable, named, opened with Enter.
  box.setAttribute('role', 'link');
  box.setAttribute('tabindex', '0');
  const jump = /^ppaction:\/\/hlinkshowjump\?jump=(\w+)/i.exec(href)?.[1].toLowerCase();
  const target =
    { nextslide: 'Next slide', previousslide: 'Previous slide', firstslide: 'First slide', lastslide: 'Last slide' }[jump ?? ''] ??
    (/(?:^|[\\/])slide(\d+)\.xml$/i.test(href) ? 'Another slide' : href);
  const text = (box.textContent ?? '').replace(/\s+/g, ' ').trim();
  box.setAttribute('aria-label', text && text !== target ? `${text} (${target})` : target);
  box.addEventListener('keydown', (event) => {
    if (!(event instanceof KeyboardEvent) || event.target !== box || (event.key !== 'Enter' && event.key !== ' ')) return;
    if (event.altKey || event.ctrlKey || event.metaKey) return;
    event.preventDefault();
    event.stopPropagation();
    pptxFollowLink(href);
  });
}

/**
 * @param {unknown} shadow pptxtojson Shadow (offsets and blur in points)
 * @returns {string} CSS filter, '' for none
 */
function pptxShadow(shadow) {
  if (!shadow || typeof shadow !== 'object') return '';
  const sh = /** @type {Record<string, any>} */ (shadow);
  const color = pptxColor(sh.color);
  if (!color) return '';
  return `drop-shadow(${pptxR(pptxNum(sh.h))}pt ${pptxR(pptxNum(sh.v))}pt ${pptxR(Math.max(0, pptxNum(sh.blur)))}pt ${color})`;
}

/**
 * The SVG of a shape (or of a text box's fill / outline), drawn in points; null when nothing would be visible.
 * @param {PptxEl} el
 * @param {PptxPlace} place
 * @param {boolean} isText
 * @returns {SVGSVGElement | null}
 */
function pptxShapeSvg(el, place, isText) {
  const w = place.width;
  const hgt = place.height;
  const shapType = isText ? 'rect' : typeof el.shapType === 'string' && el.shapType ? el.shapType : 'rect';
  const isLine = !isText && PPTX_LINE_TYPES.has(shapType);
  const stroke = pptxStroke(el);
  const defs = pptxSvg('defs');
  const fill = isLine || el.strokeOnly === true ? { paint: 'none', image: '', opacity: 1 } : pptxSvgFill(el.fill, defs);
  if (!stroke && fill.paint === 'none' && !fill.image) return null;

  const g = pptxSvg('g', { transform: `scale(${PPTX_PX_PER_PT})${pptxFlipTransform(place)}` });
  if (isLine) {
    if (!stroke) return null;
    pptxDrawConnector(g, shapType, w, hgt, el, stroke);
  } else {
    const d = isText ? pptxRectPath(w, hgt) : pptxShapePathData(el, shapType, w, hgt);
    if (fill.image) {
      const clipId = pptxNextId();
      defs.appendChild(pptxSvg('clipPath', { id: clipId }, pptxSvg('path', { d })));
      g.appendChild(
        pptxSvg('image', {
          href: fill.image,
          x: 0,
          y: 0,
          width: Math.max(w, 0.01),
          height: Math.max(hgt, 0.01),
          preserveAspectRatio: 'none',
          'clip-path': `url(#${clipId})`,
          opacity: fill.opacity < 1 ? fill.opacity : null,
        }),
      );
    }
    // Presets with holes draw them as same-direction sub-paths; everything else keeps nonzero (custom geometry
    // concatenates separate DrawingML paths, which PowerPoint fills as a union).
    const path = pptxSvg('path', { d, fill: fill.paint, 'fill-rule': PPTX_EVENODD_TYPES.has(shapType) ? 'evenodd' : null });
    if (stroke) pptxApplyStroke(path, stroke);
    g.appendChild(path);
    if (stroke && (el.strokeOnly === true || shapType === 'custom') && (pptxEndType(el.headEnd) || pptxEndType(el.tailEnd))) {
      const head = pptxMarker(el.headEnd, stroke.color, defs, true);
      const tail = pptxMarker(el.tailEnd, stroke.color, defs, false);
      if (head) path.setAttribute('marker-start', `url(#${head})`);
      if (tail) path.setAttribute('marker-end', `url(#${tail})`);
    }
  }
  if (defs.childNodes.length) g.insertBefore(defs, g.firstChild);
  const svg = /** @type {SVGSVGElement} */ (pptxSvg('svg', { class: 'pptx-svg', 'aria-hidden': 'true', focusable: 'false' }, g));
  // An SVG of zero width or height is not rendered at all: keep 1pt (horizontal / vertical lines overflow it).
  svg.style.width = `${pptxR(Math.max(w, 1))}pt`;
  svg.style.height = `${pptxR(Math.max(hgt, 1))}pt`;
  return svg;
}

/**
 * SVG transform (in points) of a flipped element, '' when not flipped.
 * @param {PptxPlace} place
 */
function pptxFlipTransform(place) {
  let t = '';
  if (place.flipH) t += ` translate(${pptxR(place.width)} 0) scale(-1 1)`;
  if (place.flipV) t += ` translate(0 ${pptxR(place.height)}) scale(1 -1)`;
  return t;
}

/**
 * Outline of an element: colour, width (pt) and dash pattern; null for no outline.
 * @param {PptxEl} el
 * @returns {{ color: string, width: number, dash: string } | null}
 */
function pptxStroke(el) {
  const width = pptxNum(el.borderWidth);
  const color = pptxColor(el.borderColor);
  if (!(width > 0) || !color) return null;
  return { color, width, dash: pptxDashArray(el.borderStrokeDasharray, width) };
}

/**
 * @param {SVGElement} node
 * @param {{ color: string, width: number, dash: string }} stroke
 */
function pptxApplyStroke(node, stroke) {
  node.setAttribute('stroke', stroke.color);
  node.setAttribute('stroke-width', String(pptxR(stroke.width)));
  if (stroke.dash) node.setAttribute('stroke-dasharray', stroke.dash);
  node.setAttribute('stroke-miterlimit', '8');
}

/**
 * @param {unknown} value pptxtojson borderStrokeDasharray
 * @param {number} width line width (pt)
 * @returns {string} SVG stroke-dasharray, '' for solid
 */
function pptxDashArray(value, width) {
  const key = String(value ?? '').trim();
  if (!key || key === '0') return '';
  const units =
    PPTX_DASHES[key] ??
    key
      .split(/[\s,]+/)
      .map(Number)
      .filter((n) => Number.isFinite(n) && n >= 0);
  if (!units.length || units.every((n) => n === 0)) return '';
  const w = Math.max(width, 0.75);
  return units.map((n) => pptxR(n * w)).join(' ');
}

/**
 * Geometry of a (non-line) shape in points: pptxtojson's path scaled from its viewBox to the element size, own
 * geometry for the common presets when there is none, otherwise a rectangle.
 * @param {PptxEl} el
 * @param {string} shapType
 * @param {number} w
 * @param {number} h
 */
function pptxShapePathData(el, shapType, w, h) {
  // pptxtojson's geometry of these presets is wrong (arrow heads from the width, callout arcs): own geometry first.
  if (PPTX_OWN_PRESETS.has(shapType)) {
    const own = pptxPresetPath(shapType, w, h, el.keypoints);
    if (own) return own;
  }
  const path = typeof el.path === 'string' ? el.path.trim() : '';
  if (path && /^[MmZzLlHhVvCcSsQqTtAa0-9eE.,+\-\s]+$/.test(path) && /\d/.test(path)) {
    const vb = el.pathViewBox && typeof el.pathViewBox === 'object' ? el.pathViewBox : {};
    const vw = pptxNum(vb.width);
    const vh = pptxNum(vb.height);
    const vx = pptxNum(vb.x);
    const vy = pptxNum(vb.y);
    const sx = vw > 0 ? w / vw : 1;
    const sy = vh > 0 ? h / vh : 1;
    if (Math.abs(sx - 1) < 1e-4 && Math.abs(sy - 1) < 1e-4 && !vx && !vy) return path;
    const scaled = pptxScalePath(path, sx, sy, vx, vy);
    if (scaled) return scaled;
  }
  return pptxPresetPath(shapType, w, h, el.keypoints) || pptxRectPath(w, h);
}

/**
 * Scales SVG path data: x' = (x - ox) * sx, y' = (y - oy) * sy (offsets for absolute commands only).
 * @param {string} d
 * @param {number} sx
 * @param {number} sy
 * @param {number} ox
 * @param {number} oy
 * @returns {string} '' when the data is not understood
 */
function pptxScalePath(d, sx, sy, ox, oy) {
  const tokens = d.match(/[a-zA-Z]|[-+]?(?:\d+\.?\d*|\.\d+)(?:[eE][-+]?\d+)?/g);
  if (!tokens) return '';
  /** @type {(string | number)[]} */
  const out = [];
  let cmd = '';
  let arg = 0;
  for (const token of tokens) {
    if (/^[a-zA-Z]$/.test(token)) {
      if (!/[MmZzLlHhVvCcSsQqTtAa]/.test(token)) return '';
      cmd = token;
      arg = 0;
      out.push(token);
      continue;
    }
    if (!cmd) return '';
    const abs = cmd === cmd.toUpperCase();
    const c = cmd.toUpperCase();
    let v = Number(token);
    /** @type {'x' | 'y' | 'rx' | 'ry' | ''} */
    let axis;
    if (c === 'H') axis = 'x';
    else if (c === 'V') axis = 'y';
    else if (c === 'A') {
      const k = arg % 7;
      axis = k === 0 ? 'rx' : k === 1 ? 'ry' : k === 5 ? 'x' : k === 6 ? 'y' : '';
    } else axis = arg % 2 === 0 ? 'x' : 'y';
    if (axis === 'x') v = (v - (abs ? ox : 0)) * sx;
    else if (axis === 'y') v = (v - (abs ? oy : 0)) * sy;
    else if (axis === 'rx') v = Math.abs(v * sx);
    else if (axis === 'ry') v = Math.abs(v * sy);
    out.push(pptxR(v, 1000));
    arg++;
  }
  return out.join(' ');
}

/** @param {number} w @param {number} h */
function pptxRectPath(w, h) {
  return `M 0 0 L ${pptxR(w)} 0 L ${pptxR(w)} ${pptxR(h)} L 0 ${pptxR(h)} Z`;
}

/**
 * DrawingML adjust value as a fraction (adjust / 100000). pptxtojson's `keypoints` hold the raw value / 50000.
 * @param {unknown} keypoints
 * @param {string} name
 * @param {number} fallback default adjust value (1/100000 units)
 */
function pptxAdj(keypoints, name, fallback) {
  const k = keypoints && typeof keypoints === 'object' ? Number(/** @type {Record<string, unknown>} */ (keypoints)[name]) : NaN;
  return (Number.isFinite(k) ? k * 50000 : fallback) / 100000;
}

/**
 * Own geometry of the common presets (DrawingML presetShapeDefinitions, default and given adjust values), used
 * when pptxtojson has no path, and to clip pictures. '' for other presets.
 * @param {string} type
 * @param {number} w
 * @param {number} h
 * @param {unknown} kp pptxtojson keypoints
 * @returns {string}
 */
function pptxPresetPath(type, w, h, kp) {
  const ss = Math.min(w, h);
  /** @param {number[][]} points */
  const poly = (points) => `M ${points.map(([x, y]) => `${pptxR(x)} ${pptxR(y)}`).join(' L ')} Z`;
  switch (type) {
    case 'rect':
      return pptxRectPath(w, h);
    case 'roundRect': {
      const r = pptxR(Math.min(ss * pptxAdj(kp, 'adj', 16667), w / 2, h / 2));
      const [W, H] = [pptxR(w), pptxR(h)];
      return `M ${r} 0 L ${pptxR(w - r)} 0 A ${r} ${r} 0 0 1 ${W} ${r} L ${W} ${pptxR(h - r)} A ${r} ${r} 0 0 1 ${pptxR(w - r)} ${H} L ${r} ${H} A ${r} ${r} 0 0 1 0 ${pptxR(h - r)} L 0 ${r} A ${r} ${r} 0 0 1 ${r} 0 Z`;
    }
    case 'ellipse': {
      const [rx, ry] = [pptxR(w / 2), pptxR(h / 2)];
      return `M 0 ${ry} A ${rx} ${ry} 0 1 1 ${pptxR(w)} ${ry} A ${rx} ${ry} 0 1 1 0 ${ry} Z`;
    }
    case 'triangle':
      return poly([[w * pptxAdj(kp, 'adj', 50000), 0], [w, h], [0, h]]);
    case 'rtTriangle':
      return poly([[0, 0], [w, h], [0, h]]);
    case 'diamond':
      return poly([[w / 2, 0], [w, h / 2], [w / 2, h], [0, h / 2]]);
    case 'parallelogram': {
      const x = Math.min(ss * pptxAdj(kp, 'adj', 25000), w);
      return poly([[x, 0], [w, 0], [w - x, h], [0, h]]);
    }
    case 'trapezoid': {
      const x = Math.min(ss * pptxAdj(kp, 'adj', 25000), w / 2);
      return poly([[0, h], [x, 0], [w - x, 0], [w, h]]);
    }
    case 'pentagon':
      return poly([[w / 2, 0], [w, h * 0.382], [w * 0.809, h], [w * 0.191, h], [0, h * 0.382]]);
    case 'hexagon': {
      const x = Math.min(ss * pptxAdj(kp, 'adj', 25000), w / 2);
      return poly([[x, 0], [w - x, 0], [w, h / 2], [w - x, h], [x, h], [0, h / 2]]);
    }
    case 'octagon': {
      const x = Math.min(ss * pptxAdj(kp, 'adj', 29289), w / 2, h / 2);
      return poly([[x, 0], [w - x, 0], [w, x], [w, h - x], [w - x, h], [x, h], [0, h - x], [0, x]]);
    }
    case 'chevron': {
      const x = Math.min(ss * pptxAdj(kp, 'adj', 50000), w);
      return poly([[0, 0], [w - x, 0], [w, h / 2], [w - x, h], [0, h], [x, h / 2]]);
    }
    case 'homePlate': {
      const x = Math.min(ss * pptxAdj(kp, 'adj', 50000), w);
      return poly([[0, 0], [w - x, 0], [w, h / 2], [w - x, h], [0, h]]);
    }
    case 'rightArrow':
    case 'leftArrow': {
      const t = h * pptxAdj(kp, 'adj1', 50000);
      const head = Math.min(ss * pptxAdj(kp, 'adj2', 50000), w);
      const [y1, y2] = [(h - t) / 2, (h + t) / 2];
      return type === 'rightArrow'
        ? poly([[0, y1], [w - head, y1], [w - head, 0], [w, h / 2], [w - head, h], [w - head, y2], [0, y2]])
        : poly([[w, y1], [head, y1], [head, 0], [0, h / 2], [head, h], [head, y2], [w, y2]]);
    }
    case 'upArrow':
    case 'downArrow': {
      const t = w * pptxAdj(kp, 'adj1', 50000);
      const head = Math.min(ss * pptxAdj(kp, 'adj2', 50000), h);
      const [x1, x2] = [(w - t) / 2, (w + t) / 2];
      return type === 'upArrow'
        ? poly([[x1, h], [x1, head], [0, head], [w / 2, 0], [w, head], [x2, head], [x2, h]])
        : poly([[x1, 0], [x1, h - head], [0, h - head], [w / 2, h], [w, h - head], [x2, h - head], [x2, 0]]);
    }
    case 'star5': {
      // DrawingML star5: radii stretched by hf / vf so the star touches all four sides of its box.
      const rx = (w / 2) * 1.05146;
      const ry = (h / 2) * 1.10557;
      const cy = ry;
      const inner = pptxAdj(kp, 'adj', 19098) * 2;
      /** @type {number[][]} */
      const points = [];
      for (let i = 0; i < 10; i++) {
        const angle = ((-90 + i * 36) * Math.PI) / 180;
        const r = i % 2 === 0 ? 1 : inner;
        points.push([w / 2 + rx * r * Math.cos(angle), cy + ry * r * Math.sin(angle)]);
      }
      return poly(points);
    }
    case 'wedgeEllipseCallout': {
      // The bubble is the ellipse from 11° before to 11° after the direction of the pointer tip.
      const [rx, ry] = [w / 2, h / 2];
      const dx = w * pptxAdj(kp, 'adj1', -20833);
      const dy = h * pptxAdj(kp, 'adj2', 62500);
      const angle = Math.atan2(dy * w, dx * h);
      const at = (/** @type {number} */ a) => [rx + rx * Math.cos(a), ry + ry * Math.sin(a)];
      const [x1, y1] = at(angle + (11 * Math.PI) / 180);
      const [x2, y2] = at(angle - (11 * Math.PI) / 180);
      return `M ${pptxR(rx + dx)} ${pptxR(ry + dy)} L ${pptxR(x1)} ${pptxR(y1)} A ${pptxR(rx)} ${pptxR(ry)} 0 1 1 ${pptxR(x2)} ${pptxR(y2)} Z`;
    }
    case 'wedgeRectCallout':
    case 'wedgeRoundRectCallout':
      return pptxWedgeRectPath(type === 'wedgeRoundRectCallout', w, h, kp);
    default:
      // Other callouts are drawn as their rectangle without the pointer.
      if (/Callout|^callout\d$/.test(type)) return pptxRectPath(w, h);
      return '';
  }
}

/**
 * DrawingML wedgeRectCallout / wedgeRoundRectCallout: the pointer leaves the side the tip is beyond (between 2/12 and
 * 5/12, or 7/12 and 10/12, of that side).
 * @param {boolean} round
 * @param {number} w
 * @param {number} h
 * @param {unknown} kp
 */
function pptxWedgeRectPath(round, w, h, kp) {
  const dx = w * pptxAdj(kp, 'adj1', -20833);
  const dy = h * pptxAdj(kp, 'adj2', 62500);
  const [xp, yp] = [w / 2 + dx, h / 2 + dy];
  const vertical = Math.abs(dy) - Math.abs((dx * h) / w) > 0;
  const [x1, x2] = dx > 0 ? [(w * 7) / 12, (w * 10) / 12] : [(w * 2) / 12, (w * 5) / 12];
  const [y1, y2] = dy > 0 ? [(h * 7) / 12, (h * 10) / 12] : [(h * 2) / 12, (h * 5) / 12];
  const r = round ? Math.min(Math.min(w, h) * pptxAdj(kp, 'adj3', 16667), w / 2, h / 2) : 0;
  /** @type {(string | number)[]} */
  const d = ['M', 0, r];
  const corner = (/** @type {number} */ x, /** @type {number} */ y) => {
    if (r > 0) d.push('A', r, r, 0, 0, 1, x, y);
  };
  const line = (/** @type {number} */ x, /** @type {number} */ y) => d.push('L', x, y);
  corner(r, 0);
  if (vertical && dy < 0) [[x1, 0], [xp, yp], [x2, 0]].forEach(([x, y]) => line(x, y));
  line(w - r, 0);
  corner(w, r);
  if (!vertical && dx > 0) [[w, y1], [xp, yp], [w, y2]].forEach(([x, y]) => line(x, y));
  line(w, h - r);
  corner(w - r, h);
  if (vertical && dy > 0) [[x2, h], [xp, yp], [x1, h]].forEach(([x, y]) => line(x, y));
  line(r, h);
  corner(0, h - r);
  if (!vertical && dx <= 0) [[0, y2], [xp, yp], [0, y1]].forEach(([x, y]) => line(x, y));
  d.push('Z');
  return d.map((v) => (typeof v === 'number' ? pptxR(v) : v)).join(' ');
}

/**
 * The text rectangle of a preset (DrawingML presetShapeDefinitions <a:rect>) in points, null for the whole box.
 * @param {string} type
 * @param {number} w
 * @param {number} h
 * @param {unknown} kp pptxtojson keypoints
 * @returns {{ l: number, t: number, r: number, b: number } | null}
 */
function pptxTextRect(type, w, h, kp) {
  const ss = Math.min(w, h);
  if (!(ss > 0)) return null;
  switch (type) {
    case 'ellipse':
    case 'wedgeEllipseCallout': {
      const [dx, dy] = [(w / 2) * (1 - Math.SQRT1_2), (h / 2) * (1 - Math.SQRT1_2)];
      return { l: dx, t: dy, r: w - dx, b: h - dy };
    }
    case 'roundRect':
    case 'wedgeRoundRectCallout': {
      const i = Math.min(ss * pptxAdj(kp, type === 'roundRect' ? 'adj' : 'adj3', 16667), w / 2, h / 2) * 0.29289;
      return { l: i, t: i, r: w - i, b: h - i };
    }
    case 'triangle': {
      const x1 = (w * pptxAdj(kp, 'adj', 50000)) / 2;
      return { l: x1, t: h / 2, r: x1 + w / 2, b: h };
    }
    case 'rtTriangle':
      return { l: w / 12, t: (h * 7) / 12, r: (w * 7) / 12, b: (h * 11) / 12 };
    case 'diamond':
      return { l: w / 4, t: h / 4, r: (w * 3) / 4, b: (h * 3) / 4 };
    case 'parallelogram': {
      const max = w / ss;
      const q = (1 + (5 * Math.min(pptxAdj(kp, 'adj', 25000), max)) / max) / 12;
      return { l: q * w, t: q * h, r: w - q * w, b: h - q * h };
    }
    case 'trapezoid': {
      const max = (0.5 * w) / ss;
      const f = Math.min(pptxAdj(kp, 'adj', 25000), max) / max / 3;
      return { l: f * w, t: f * h, r: w - f * w, b: h };
    }
    case 'pentagon':
      return { l: w * 0.191, t: h * 0.236, r: w * 0.809, b: h };
    case 'octagon': {
      const i = Math.min(ss * pptxAdj(kp, 'adj', 29289), w / 2, h / 2) / 2;
      return { l: i, t: i, r: w - i, b: h - i };
    }
    case 'chevron': {
      const x1 = Math.min(ss * pptxAdj(kp, 'adj', 50000), w);
      return w - x1 > x1 ? { l: x1, t: 0, r: w - x1, b: h } : null;
    }
    case 'homePlate': {
      const x1 = Math.min(ss * pptxAdj(kp, 'adj', 50000), w);
      return { l: 0, t: 0, r: (w - x1 + w) / 2, b: h };
    }
    case 'rightArrow':
    case 'leftArrow': {
      const y1 = h / 2 - (h * pptxAdj(kp, 'adj1', 50000)) / 2;
      const head = Math.min(ss * pptxAdj(kp, 'adj2', 50000), w);
      const back = (y1 * head) / (h / 2);
      return type === 'rightArrow' ? { l: 0, t: y1, r: w - head + back, b: h - y1 } : { l: head - back, t: y1, r: w, b: h - y1 };
    }
    case 'upArrow':
    case 'downArrow': {
      const x1 = w / 2 - (w * pptxAdj(kp, 'adj1', 50000)) / 2;
      const head = Math.min(ss * pptxAdj(kp, 'adj2', 50000), h);
      const back = (x1 * head) / (w / 2);
      return type === 'upArrow' ? { l: x1, t: head - back, r: w - x1, b: h } : { l: x1, t: 0, r: w - x1, b: h - head + back };
    }
    default:
      return null;
  }
}

/**
 * pptxtojson LineEnd type, '' for none.
 * @param {unknown} end
 */
function pptxEndType(end) {
  const type = end && typeof end === 'object' ? /** @type {Record<string, unknown>} */ (end).type : undefined;
  return typeof type === 'string' && type !== 'none' ? type : '';
}

/**
 * Arrowhead outline in line-width units, tip at the origin, pointing along +x; `cut`: how far the line must stop
 * before the tip so it does not show through the head.
 * @param {unknown} end
 * @returns {{ d: string, filled: boolean, cut: number } | null}
 */
function pptxEndShape(end) {
  const type = pptxEndType(end);
  if (!type) return null;
  const e = /** @type {Record<string, unknown>} */ (end);
  const L = PPTX_END_SIZES[String(e.length)] ?? 3;
  const W = PPTX_END_SIZES[String(e.width)] ?? 3;
  const hw = W / 2;
  switch (type) {
    case 'stealth':
      return { d: `M 0 0 L ${-L} ${-hw} L ${-L * 0.7} 0 L ${-L} ${hw} Z`, filled: true, cut: L * 0.5 };
    case 'arrow':
      return { d: `M ${-L} ${-hw} L 0 0 L ${-L} ${hw}`, filled: false, cut: 0.5 };
    case 'diamond':
      return { d: `M ${L / 2} 0 L 0 ${-hw} L ${-L / 2} 0 L 0 ${hw} Z`, filled: true, cut: 0 };
    case 'oval':
      return { d: `M ${L / 2} 0 A ${L / 2} ${hw} 0 1 1 ${-L / 2} 0 A ${L / 2} ${hw} 0 1 1 ${L / 2} 0 Z`, filled: true, cut: 0 };
    default: // triangle (and unknown types)
      return { d: `M 0 0 L ${-L} ${-hw} L ${-L} ${hw} Z`, filled: true, cut: L * 0.6 };
  }
}

/**
 * SVG marker for a line end of a path whose geometry is not ours (arcs, custom lines). Returns its id.
 * @param {unknown} end
 * @param {string} color
 * @param {SVGElement} defs
 * @param {boolean} atStart
 * @returns {string}
 */
function pptxMarker(end, color, defs, atStart) {
  const shape = pptxEndShape(end);
  if (!shape) return '';
  const id = pptxNextId();
  const path = pptxSvg('path', shape.filled ? { d: shape.d, fill: color } : { d: shape.d, fill: 'none', stroke: color, 'stroke-width': 1 });
  defs.appendChild(
    pptxSvg(
      'marker',
      { id, viewBox: '-6 -6 12 12', refX: 0, refY: 0, markerWidth: 12, markerHeight: 12, markerUnits: 'strokeWidth', orient: atStart ? 'auto-start-reverse' : 'auto', overflow: 'visible' },
      path,
    ),
  );
  return id;
}

/**
 * Lines and connectors (DrawingML geometry, adjust values from keypoints): the line, shortened under its
 * arrowheads, and the heads drawn at the true end points.
 * @param {SVGElement} g
 * @param {string} type
 * @param {number} w
 * @param {number} h
 * @param {PptxEl} el
 * @param {{ color: string, width: number, dash: string }} stroke
 */
function pptxDrawConnector(g, type, w, h, el, stroke) {
  const kp = el.keypoints;
  /** @type {number[]} */
  const start = [0, 0];
  /** @type {{ c?: number[][], p: number[] }[]} */
  let segs;
  switch (type) {
    case 'bentConnector2':
      segs = [{ p: [w, 0] }, { p: [w, h] }];
      break;
    case 'bentConnector3': {
      const x1 = w * pptxAdj(kp, 'adj1', 50000);
      segs = [{ p: [x1, 0] }, { p: [x1, h] }, { p: [w, h] }];
      break;
    }
    case 'bentConnector4': {
      const x1 = w * pptxAdj(kp, 'adj1', 50000);
      const y2 = h * pptxAdj(kp, 'adj2', 50000);
      segs = [{ p: [x1, 0] }, { p: [x1, y2] }, { p: [w, y2] }, { p: [w, h] }];
      break;
    }
    case 'bentConnector5': {
      const x1 = w * pptxAdj(kp, 'adj1', 50000);
      const y2 = h * pptxAdj(kp, 'adj2', 50000);
      const x3 = w * pptxAdj(kp, 'adj3', 50000);
      segs = [{ p: [x1, 0] }, { p: [x1, y2] }, { p: [x3, y2] }, { p: [x3, h] }, { p: [w, h] }];
      break;
    }
    case 'curvedConnector2':
      segs = [{ c: [[w / 2, 0], [w, h / 2]], p: [w, h] }];
      break;
    case 'curvedConnector3': {
      const x2 = w * pptxAdj(kp, 'adj1', 50000);
      segs = [
        { c: [[x2 / 2, 0], [x2, h / 4]], p: [x2, h / 2] },
        { c: [[x2, (h * 3) / 4], [(w + x2) / 2, h]], p: [w, h] },
      ];
      break;
    }
    case 'curvedConnector4':
    case 'curvedConnector5': {
      const x2 = w * pptxAdj(kp, 'adj1', 50000);
      const y4 = h * pptxAdj(kp, 'adj2', 50000);
      const x3 = (w + x2) / 2;
      const y1 = y4 / 2;
      segs = [
        { c: [[x2 / 2, 0], [x2, y1 / 2]], p: [x2, y1] },
        { c: [[x2, (y1 + y4) / 2], [(x2 + x3) / 2, y4]], p: [x3, y4] },
        { c: [[(x3 + w) / 2, y4], [w, (h + y4) / 2]], p: [w, h] },
      ];
      break;
    }
    default: // line, straightConnector1
      segs = [{ p: [w, h] }];
  }

  const head = pptxEndShape(el.headEnd);
  const tail = pptxEndShape(el.tailEnd);
  const sw = stroke.width;
  const last = segs[segs.length - 1];
  const beforeEnd = last.c ? last.c[last.c.length - 1] : segs.length > 1 ? segs[segs.length - 2].p : start;
  const afterStart = segs[0].c ? segs[0].c[0] : segs[0].p;
  const from = head ? pptxMoveToward(start, afterStart, head.cut * sw) : start;
  const to = tail ? pptxMoveToward(last.p, beforeEnd, tail.cut * sw) : last.p;

  /** @param {number[]} p */
  const pt = (p) => `${pptxR(p[0])} ${pptxR(p[1])}`;
  let d = `M ${pt(from)}`;
  segs.forEach((seg, i) => {
    const p = i === segs.length - 1 ? to : seg.p;
    d += seg.c ? ` C ${pt(seg.c[0])} ${pt(seg.c[1])} ${pt(p)}` : ` L ${pt(p)}`;
  });
  const line = pptxSvg('path', { d, fill: 'none', 'stroke-linejoin': 'round' });
  pptxApplyStroke(line, stroke);
  g.appendChild(line);
  if (head) g.appendChild(pptxEndPath(head, start, afterStart, sw, stroke.color));
  if (tail) g.appendChild(pptxEndPath(tail, last.p, beforeEnd, sw, stroke.color));
}

/**
 * Point `p` moved towards `q` by `distance` (at most 45 % of the way).
 * @param {number[]} p
 * @param {number[]} q
 * @param {number} distance
 */
function pptxMoveToward(p, q, distance) {
  const dx = q[0] - p[0];
  const dy = q[1] - p[1];
  const len = Math.hypot(dx, dy);
  if (!len || !(distance > 0)) return p;
  const t = Math.min(distance, len * 0.45) / len;
  return [p[0] + dx * t, p[1] + dy * t];
}

/**
 * An arrowhead at `tip`, pointing away from `from`.
 * @param {{ d: string, filled: boolean }} shape
 * @param {number[]} tip
 * @param {number[]} from
 * @param {number} sw line width (pt)
 * @param {string} color
 */
function pptxEndPath(shape, tip, from, sw, color) {
  const dx = tip[0] - from[0];
  const dy = tip[1] - from[1];
  const angle = dx || dy ? (Math.atan2(dy, dx) * 180) / Math.PI : 0;
  return pptxSvg('path', {
    d: shape.d,
    transform: `translate(${pptxR(tip[0])} ${pptxR(tip[1])}) rotate(${pptxR(angle)}) scale(${pptxR(Math.max(sw, 0.5), 1000)})`,
    fill: shape.filled ? color : 'none',
    stroke: shape.filled ? null : color,
    'stroke-width': shape.filled ? null : 1,
    'stroke-linejoin': 'miter',
  });
}

/**
 * Fill of a shape as an SVG paint (gradients go into `defs`) or a picture.
 * @param {unknown} fill pptxtojson Fill
 * @param {SVGElement} defs
 * @returns {{ paint: string, image: string, opacity: number }}
 */
function pptxSvgFill(fill, defs) {
  const none = { paint: 'none', image: '', opacity: 1 };
  if (!fill || typeof fill !== 'object') return none;
  const f = /** @type {Record<string, any>} */ (fill);
  switch (f.type) {
    case 'color':
      return { ...none, paint: pptxColor(f.value) || 'none' };
    case 'gradient': {
      const id = pptxGradientDef(f.value, defs);
      return { ...none, paint: id ? `url(#${id})` : 'none' };
    }
    case 'image': {
      const value = f.value && typeof f.value === 'object' ? f.value : {};
      const image = pptxImageUri(value.base64);
      const opacity = pptxNum(value.opacity, 1);
      return { paint: 'none', image, opacity: opacity > 0 && opacity <= 1 ? opacity : 1 };
    }
    case 'pattern':
      return { ...none, paint: pptxPatternColor(f.value) || 'none' };
    default:
      return none;
  }
}

/**
 * Gradient stops: offsets in percent, valid colours only.
 * @param {unknown} value pptxtojson GradientFill value
 * @returns {{ offset: number, color: string }[]}
 */
function pptxGradientStops(value) {
  const colors = value && typeof value === 'object' ? /** @type {Record<string, any>} */ (value).colors : null;
  if (!Array.isArray(colors)) return [];
  /** @type {{ offset: number, color: string }[]} */
  const stops = [];
  for (const stop of colors) {
    const color = pptxColor(stop?.color);
    if (!color) continue;
    stops.push({ offset: clamp(pptxNum(parseFloat(String(stop.pos))), 0, 100), color });
  }
  return stops.sort((a, b) => a.offset - b.offset);
}

/**
 * Gradient stops with in-between stops blended in linear light, as PowerPoint blends (the browser blends in sRGB,
 * which makes the middle tones too dark). Colours it cannot read are kept as they are.
 * @param {{ offset: number, color: string }[]} stops
 * @returns {{ offset: number, color: string }[]}
 */
function pptxLinearStops(stops) {
  /** @param {string} color */
  const read = (color) => {
    const hex = pptxRgba(color);
    if (hex) return hex;
    const m = /^rgba?\(\s*([\d.]+)[\s,]+([\d.]+)[\s,]+([\d.]+)(?:[\s,/]+([\d.]+)(%?))?\s*\)$/i.exec(color);
    if (!m) return null;
    const alpha = m[4] === undefined ? 1 : Number(m[4]) / (m[5] ? 100 : 1);
    return [Number(m[1]), Number(m[2]), Number(m[3]), alpha];
  };
  const toLinear = (/** @type {number} */ c) => (c <= 0.04045 ? c / 12.92 : ((c + 0.055) / 1.055) ** 2.4);
  const fromLinear = (/** @type {number} */ c) => (c <= 0.0031308 ? c * 12.92 : 1.055 * c ** (1 / 2.4) - 0.055);
  /** @type {{ offset: number, color: string }[]} */
  const out = [];
  stops.forEach((stop, i) => {
    const prev = stops[i - 1];
    const a = prev ? read(prev.color) : null;
    const b = read(stop.color);
    if (prev && a && b && stop.offset > prev.offset) {
      for (let k = 1; k < PPTX_GRADIENT_STEPS; k++) {
        const t = k / PPTX_GRADIENT_STEPS;
        const rgb = [0, 1, 2].map((j) => Math.round(fromLinear(toLinear(a[j] / 255) * (1 - t) + toLinear(b[j] / 255) * t) * 255));
        const alpha = pptxR(a[3] * (1 - t) + b[3] * t, 1000);
        out.push({ offset: prev.offset + (stop.offset - prev.offset) * t, color: `rgba(${rgb.join(', ')}, ${alpha})` });
      }
    }
    out.push(stop);
  });
  return out;
}

/**
 * Adds a <linearGradient> / <radialGradient> to `defs`; returns its id ('' without stops).
 * DrawingML angles: 0° = left to right, 90° = top to bottom; path gradients start at the centre.
 * @param {unknown} value
 * @param {SVGElement} defs
 */
function pptxGradientDef(value, defs) {
  const stops = pptxGradientStops(value);
  if (!stops.length) return '';
  const v = /** @type {Record<string, any>} */ (value);
  const id = pptxNextId();
  let grad;
  if (v.path === 'circle' || v.path === 'rect' || v.path === 'shape') {
    grad = pptxSvg('radialGradient', { id, cx: '50%', cy: '50%', r: '50%' });
  } else {
    const rad = (pptxNum(v.rot) * Math.PI) / 180;
    const dx = Math.cos(rad) / 2;
    const dy = Math.sin(rad) / 2;
    grad = pptxSvg('linearGradient', { id, x1: pptxR(0.5 - dx, 1000), y1: pptxR(0.5 - dy, 1000), x2: pptxR(0.5 + dx, 1000), y2: pptxR(0.5 + dy, 1000) });
  }
  for (const stop of pptxLinearStops(stops)) grad.appendChild(pptxSvg('stop', { offset: `${pptxR(stop.offset)}%`, 'stop-color': stop.color }));
  defs.appendChild(grad);
  return id;
}

/**
 * CSS gradient of a fill value ('' without stops).
 * @param {unknown} value
 */
function pptxCssGradient(value) {
  const stops = pptxGradientStops(value);
  if (!stops.length) return '';
  const list = pptxLinearStops(stops)
    .map((s) => `${s.color} ${pptxR(s.offset)}%`)
    .join(', ');
  const v = /** @type {Record<string, any>} */ (value);
  if (v.path === 'circle' || v.path === 'rect' || v.path === 'shape') return `radial-gradient(closest-side, ${list})`;
  return `linear-gradient(${pptxR(pptxNum(v.rot) + 90)}deg, ${list})`;
}

/**
 * A pattern fill drawn as one colour: foreground and background mixed by the pattern's density.
 * @param {unknown} value pptxtojson PatternFill value
 */
function pptxPatternColor(value) {
  if (!value || typeof value !== 'object') return '';
  const v = /** @type {Record<string, any>} */ (value);
  const fg = pptxColor(v.foregroundColor);
  const bg = pptxColor(v.backgroundColor);
  if (!fg || !bg) return fg || bg;
  const type = String(v.type || '');
  const pct = /^pct(\d+)$/.exec(type);
  const amount = pct ? Number(pct[1]) / 100 : /^dk/.test(type) ? 0.7 : /^lt/.test(type) ? 0.3 : 0.5;
  return pptxMixColors(fg, bg, amount);
}

/**
 * Slide background (resolved by the host through layout / master; null = white).
 * @param {HTMLElement} el
 * @param {unknown} fill
 */
function pptxApplyBackground(el, fill) {
  el.style.backgroundColor = '#ffffff';
  if (!fill || typeof fill !== 'object') return;
  const f = /** @type {Record<string, any>} */ (fill);
  switch (f.type) {
    case 'color': {
      const color = pptxColor(f.value);
      if (color) el.style.backgroundColor = color;
      break;
    }
    case 'gradient': {
      const css = pptxCssGradient(f.value);
      if (css) el.style.backgroundImage = css;
      break;
    }
    case 'image': {
      const src = pptxImageUri(f.value && typeof f.value === 'object' ? f.value.base64 : '');
      if (src) {
        el.style.backgroundImage = `url("${src}")`;
        el.style.backgroundSize = '100% 100%';
      }
      break;
    }
    case 'pattern': {
      const color = pptxPatternColor(f.value);
      if (color) el.style.backgroundColor = color;
      break;
    }
  }
}

/**
 * Dark slide backgrounds get light chart text.
 * @param {unknown} fill
 */
function pptxIsDarkFill(fill) {
  if (!fill || typeof fill !== 'object') return false;
  const f = /** @type {Record<string, any>} */ (fill);
  /** @type {string[]} */
  let colors = [];
  if (f.type === 'color') colors = [pptxColor(f.value)];
  else if (f.type === 'gradient') colors = pptxGradientStops(f.value).map((s) => s.color);
  else if (f.type === 'pattern') colors = [pptxPatternColor(f.value)];
  const lums = colors.map(pptxLuminance).filter((l) => l !== null);
  return lums.length > 0 && lums.reduce((a, b) => /** @type {number} */ (a) + /** @type {number} */ (b), 0) / lums.length < 0.4;
}

// ----- PPTX: TEXT -----

/**
 * The text of a shape / text box: sanitized HTML in a box with the element's insets and vertical anchor.
 * @param {PptxEl} el
 * @param {PptxPlace} place
 * @returns {HTMLElement | null}
 */
function pptxTextLayer(el, place) {
  const html = typeof el.content === 'string' ? el.content : '';
  if (!html || !pptxHasText(html)) return null;
  const anchor = el.vAlign === 'mid' ? 'mid' : el.vAlign === 'down' ? 'down' : 'up';
  const layer = h('div', { class: `pptx-text pptx-anchor-${anchor}` });
  const inset = el.textInset && typeof el.textInset === 'object' ? el.textInset : PPTX_DEFAULT_INSET;
  // The text sits in the preset's text rectangle (a triangle's lower middle, an arrow's shaft…), mirrored with a flip.
  const rect = el.type === 'shape' ? pptxTextRect(String(el.shapType || ''), place.width, place.height, el.keypoints) : null;
  /** @type {Record<string, number>} */
  const off = rect ? { l: rect.l, t: rect.t, r: place.width - rect.r, b: place.height - rect.b } : { l: 0, t: 0, r: 0, b: 0 };
  if (place.flipH !== place.flipV) [off.l, off.r] = [off.r, off.l];
  layer.style.padding = ['t', 'r', 'b', 'l']
    .map((k) => `${pptxR(Math.max(0, pptxNum(inset[k], /** @type {any} */ (PPTX_DEFAULT_INSET)[k])) + Math.max(0, off[k]))}pt`)
    .join(' ');
  if (el.wrap === false) layer.classList.add('pptx-nowrap');
  if (el.isVertical === true) layer.classList.add('pptx-vertical');
  // PowerPoint turns the text of a vertically flipped shape upside down (a horizontal flip leaves it readable);
  // 270° vertical text (bodyPr vert270) is vertical text turned upside down.
  if (place.flipV !== (el.vert270 === true)) layer.style.transform = 'rotate(180deg)';
  const body = h('div', { class: 'pptx-text-body' });
  body.innerHTML = sanitize(html, DOCX_SANITIZE_OPTIONS);
  pptxFixText(body);
  const autoFit = el.autoFit && typeof el.autoFit === 'object' ? el.autoFit : null;
  const fontScale = autoFit && autoFit.type === 'text' ? pptxNum(autoFit.fontScale) : 0;
  if (fontScale > 0 && fontScale < 100) body.style.zoom = String(fontScale / 100);
  layer.appendChild(body);
  return layer;
}

/**
 * Whether text HTML has anything but tags and white space.
 * @param {string} html
 */
function pptxHasText(html) {
  // A zero-width space is the text of an empty paragraph (pptx.ts sizes it like PowerPoint).
  return /\S/.test(html.replace(/<[^>]*>/g, '').split(String.fromCharCode(0x200b)).join('').replace(/&nbsp;|&#160;|&#xa0;| /gi, ' '));
}

/**
 * pptxtojson writes every space as &nbsp; (nothing would wrap): back to spaces, kept by `white-space: pre-wrap`.
 * Fonts get fallbacks so a font that is not installed degrades to a similar one, not the browser's serif default.
 * @param {HTMLElement} scope
 */
function pptxFixText(scope) {
  const walker = document.createTreeWalker(scope, NodeFilter.SHOW_TEXT);
  for (let node = walker.nextNode(); node; node = walker.nextNode()) {
    const text = /** @type {Text} */ (node);
    if (text.data.includes(' ')) text.data = text.data.replace(/ /g, ' ');
  }
  scope.querySelectorAll('[style]').forEach((el) => {
    const style = /** @type {HTMLElement} */ (el).style;
    if (style && style.fontFamily) style.fontFamily = pptxFontStack(style.fontFamily);
  });
  scope.querySelectorAll('p').forEach((p) => {
    // The line box of a paragraph is as tall as its largest run (pptxtojson sizes the runs only; the slide's 18pt
    // would otherwise be the smallest line height).
    let size = 0;
    p.querySelectorAll('span').forEach((span) => {
      size = Math.max(size, pptxPt(/** @type {HTMLElement} */ (span).style.fontSize));
    });
    if (size > 0) p.style.fontSize = `${pptxR(size)}pt`;
    // The bullet hangs at marL + indent (never left of the text box) and the text starts at marL.
    const bullet = p.querySelector('.pptx-bullet');
    if (bullet instanceof HTMLElement) {
      const indent = pptxPt(p.style.textIndent);
      if (indent < 0 && pptxPt(p.style.marginLeft) + indent < 0) p.style.marginLeft = `${pptxR(-indent)}pt`;
      if (indent < 0) bullet.style.minWidth = `${pptxR(-indent)}pt`;
      else bullet.style.paddingRight = '0.3em';
    }
  });
}

/**
 * A CSS length of pptxtojson's HTML in points (pt or px; 0 for anything else).
 * @param {string} value
 */
function pptxPt(value) {
  const m = /^(-?[\d.]+)(pt|px)$/.exec(String(value || '').trim());
  if (!m) return 0;
  const n = Number(m[1]);
  return Number.isFinite(n) ? (m[2] === 'px' ? n * 0.75 : n) : 0;
}

/**
 * @param {string} family CSS font-family value of a text run
 */
function pptxFontStack(family) {
  if (/\b(?:sans-serif|serif|monospace|system-ui)\s*$/i.test(family)) return family;
  if (/mono|consol|courier|code/i.test(family)) return `${family}, ${PPTX_MONO_FALLBACK}`;
  if (/times|georgia|cambria|garamond|palatino|book antiqua|baskerville|minion|serif/i.test(family) && !/sans/i.test(family)) {
    return `${family}, ${PPTX_SERIF_FALLBACK}`;
  }
  return `${family}, ${PPTX_SANS_FALLBACK}`;
}

// ----- PPTX: PICTURES, TABLES, GROUPS, MEDIA -----

/**
 * A picture: cropped (srcRect, percent), clipped to its shape, flipped, with its outline.
 * @param {PptxEl} el
 * @param {PptxBuildContext} ctx
 * @param {PptxMirror | null} mirror
 */
function pptxBuildImage(el, ctx, mirror) {
  const place = pptxPlace(el, mirror);
  const box = pptxBox(place, 'pptx-image');
  if (!ctx.thumb) pptxSetLink(box, el.link);
  const src = pptxImageUri(el.base64);
  if (!src) {
    box.classList.add('pptx-image-missing');
    return box;
  }
  const w = place.width;
  const hgt = place.height;
  const crop = el.rect && typeof el.rect === 'object' ? el.rect : {};
  const [cl, ct, cr, cb] = ['l', 't', 'r', 'b'].map((k) => clamp(pptxNum(crop[k]) / 100, -10, 0.99));
  const visibleW = Math.max(0.01, 1 - cl - cr);
  const visibleH = Math.max(0.01, 1 - ct - cb);
  const geom = typeof el.geom === 'string' && el.geom ? el.geom : 'rect';
  const clipPath = geom === 'rect' ? '' : pptxPresetPath(geom, w, hgt, null);
  const stroke = pptxStroke(el);

  if (!clipPath && !stroke) {
    const img = h('img', { class: 'pptx-img', src, alt: '', draggable: 'false' });
    img.style.width = `${pptxR(100 / visibleW, 1000)}%`;
    img.style.height = `${pptxR(100 / visibleH, 1000)}%`;
    img.style.left = `${pptxR((-cl / visibleW) * 100, 1000)}%`;
    img.style.top = `${pptxR((-ct / visibleH) * 100, 1000)}%`;
    const clip = h('div', { class: 'pptx-img-clip' }, img);
    if (place.flipH || place.flipV) clip.style.transform = `scale(${place.flipH ? -1 : 1}, ${place.flipV ? -1 : 1})`;
    box.appendChild(clip);
    return box;
  }

  // Shaped or outlined picture: SVG (clip path in points, outline on the same geometry).
  const d = clipPath || pptxRectPath(w, hgt);
  const clipId = pptxNextId();
  const g = pptxSvg(
    'g',
    { transform: `scale(${PPTX_PX_PER_PT})${pptxFlipTransform(place)}` },
    pptxSvg('defs', null, pptxSvg('clipPath', { id: clipId }, pptxSvg('path', { d }))),
    pptxSvg('image', {
      href: src,
      x: pptxR((-cl / visibleW) * w),
      y: pptxR((-ct / visibleH) * hgt),
      width: pptxR(Math.max(w, 0.01) / visibleW),
      height: pptxR(Math.max(hgt, 0.01) / visibleH),
      preserveAspectRatio: 'none',
      'clip-path': `url(#${clipId})`,
    }),
  );
  if (stroke) {
    const outline = pptxSvg('path', { d, fill: 'none' });
    pptxApplyStroke(outline, stroke);
    g.appendChild(outline);
  }
  const svg = pptxSvg('svg', { class: 'pptx-svg', role: 'img', 'aria-label': 'Picture', focusable: 'false' }, g);
  /** @type {SVGSVGElement} */ (svg).style.width = `${pptxR(Math.max(w, 1))}pt`;
  /** @type {SVGSVGElement} */ (svg).style.height = `${pptxR(Math.max(hgt, 1))}pt`;
  box.appendChild(svg);
  return box;
}

/**
 * An equation: its fallback picture, or its text.
 * @param {PptxEl} el
 * @param {PptxMirror | null} mirror
 */
function pptxBuildMath(el, mirror) {
  const box = pptxBox(pptxPlace(el, mirror), 'pptx-math');
  const src = pptxImageUri(el.picBase64);
  const text = typeof el.text === 'string' && el.text ? el.text : typeof el.latex === 'string' ? el.latex : '';
  if (src) box.appendChild(h('img', { class: 'pptx-math-img', src, alt: text || 'Equation', draggable: 'false' }));
  else if (text) box.appendChild(h('span', { class: 'pptx-math-text' }, text));
  return box;
}

/**
 * A table: column widths and row heights in points; merged cells span; cell fills, text colours and borders.
 * @param {PptxEl} el
 * @param {PptxMirror | null} mirror
 */
function pptxBuildTable(el, mirror) {
  const place = pptxPlace(el, mirror);
  const box = pptxBox(place, 'pptx-table-box');
  const rows = Array.isArray(el.data) ? el.data : [];
  const colWidths = Array.isArray(el.colWidths) ? el.colWidths.map((w) => Math.max(0, pptxNum(w))) : [];
  const rowHeights = Array.isArray(el.rowHeights) ? el.rowHeights : [];
  const colCount = Math.max(colWidths.length, ...rows.map((r) => (Array.isArray(r) ? r.length : 0)));
  const outer = el.borders && typeof el.borders === 'object' ? el.borders : {};
  const table = h('table', { class: 'pptx-table' });
  const totalWidth = colWidths.reduce((a, b) => a + b, 0);
  table.style.width = `${pptxR(totalWidth > 0 ? totalWidth : place.width)}pt`;
  if (colWidths.length) {
    table.appendChild(
      h(
        'colgroup',
        null,
        colWidths.map((w) => {
          const col = h('col');
          col.style.width = `${pptxR(w)}pt`;
          return col;
        }),
      ),
    );
  }
  const tbody = h('tbody');
  rows.forEach((row, i) => {
    const tr = h('tr');
    const height = pptxNum(rowHeights[i]);
    if (height > 0) tr.style.height = `${pptxR(height)}pt`;
    (Array.isArray(row) ? row : []).forEach((cell, j) => {
      if (!cell || typeof cell !== 'object' || cell.hMerge || cell.vMerge) return;
      const td = /** @type {HTMLTableCellElement} */ (h('td'));
      const rowSpan = Number.isInteger(cell.rowSpan) && cell.rowSpan > 1 ? cell.rowSpan : 1;
      const colSpan = Number.isInteger(cell.colSpan) && cell.colSpan > 1 ? cell.colSpan : 1;
      if (rowSpan > 1) td.rowSpan = rowSpan;
      if (colSpan > 1) td.colSpan = colSpan;
      const fillColor = pptxColor(cell.fillColor);
      if (fillColor) td.style.backgroundColor = fillColor;
      const fontColor = pptxColor(cell.fontColor);
      if (fontColor) td.style.color = fontColor;
      if (cell.fontBold === true) td.style.fontWeight = 'bold';
      td.style.verticalAlign = cell.vAlign === 'mid' ? 'middle' : cell.vAlign === 'down' ? 'bottom' : 'top';
      const borders = cell.borders && typeof cell.borders === 'object' ? cell.borders : {};
      /** @type {[string, unknown][]} */
      const sides = [
        ['borderTop', borders.top ?? (i === 0 ? outer.top : undefined)],
        ['borderBottom', borders.bottom ?? (i + rowSpan >= rows.length ? outer.bottom : undefined)],
        ['borderLeft', borders.left ?? (j === 0 ? outer.left : undefined)],
        ['borderRight', borders.right ?? (j + colSpan >= colCount ? outer.right : undefined)],
      ];
      for (const [prop, border] of sides) {
        const css = pptxCssBorder(border);
        if (css) /** @type {any} */ (td.style)[prop] = css;
      }
      const margin = cell.margin && typeof cell.margin === 'object' ? cell.margin : null;
      if (margin) td.style.padding = ['t', 'r', 'b', 'l'].map((k) => `${pptxR(Math.max(0, pptxNum(margin[k])))}pt`).join(' ');
      const text = h('div', { class: 'pptx-cell-text' });
      text.innerHTML = sanitize(typeof cell.text === 'string' ? cell.text : '', DOCX_SANITIZE_OPTIONS);
      pptxFixText(text);
      td.appendChild(text);
      tr.appendChild(td);
    });
    tbody.appendChild(tr);
  });
  table.appendChild(tbody);
  box.appendChild(table);
  return box;
}

/**
 * CSS border of a pptxtojson Border ('' for none).
 * @param {unknown} border
 */
function pptxCssBorder(border) {
  if (!border || typeof border !== 'object') return '';
  const b = /** @type {Record<string, any>} */ (border);
  const width = pptxNum(b.borderWidth);
  const color = pptxColor(b.borderColor);
  if (!(width > 0) || !color) return '';
  const style = b.borderType === 'dashed' || b.borderType === 'dotted' ? b.borderType : 'solid';
  return `${pptxR(width)}pt ${style} ${color}`;
}

/**
 * A group (or SmartArt drawing): children in the group's coordinates; a flipped group mirrors their boxes.
 * @param {PptxEl} el
 * @param {PptxBuildContext} ctx
 * @param {PptxMirror | null} mirror
 */
function pptxBuildGroup(el, ctx, mirror) {
  const place = pptxPlace(el, mirror);
  const box = pptxBox(place, el.type === 'diagram' ? 'pptx-group pptx-diagram' : 'pptx-group');
  const childMirror = place.flipH || place.flipV ? { w: place.width, h: place.height, flipH: place.flipH, flipV: place.flipV } : null;
  for (const child of Array.isArray(el.elements) ? el.elements : []) {
    const node = pptxBuildElementSafe(child, ctx, childMirror);
    if (node) box.appendChild(node);
  }
  return box.childNodes.length ? box : null;
}

/**
 * Video / audio: a placeholder (media is never played or embedded).
 * @param {PptxEl} el
 * @param {PptxBuildContext} ctx
 * @param {PptxMirror | null} mirror
 */
function pptxBuildMedia(el, ctx, mirror) {
  const place = pptxPlace(el, mirror);
  const box = pptxBox(place, 'pptx-media');
  const video = el.mediaType !== 'audio';
  const label = video ? 'Video' : 'Audio';
  box.style.fontSize = `${pptxR(clamp(Math.min(place.width / 10, place.height / 4), 5, 18))}pt`;
  box.setAttribute('role', 'img');
  box.setAttribute('aria-label', `${label} (not played in FileStudio)`);
  box.title = `${label}: not played in FileStudio`;
  appendChildren(box, [
    icon(video ? PPTX_ICONS.film : PPTX_ICONS.speaker, 'fv-icon pptx-media-icon'),
    h('span', { class: 'pptx-media-label' }, label),
    ctx.thumb ? null : h('span', { class: 'pptx-media-note' }, 'not played in FileStudio'),
  ]);
  return box;
}

// ----- PPTX: CHARTS -----

/**
 * @param {PptxEl} el
 * @returns {string} 'bar' | 'line' | 'area' | 'pie' | 'doughnut' | 'scatter', '' when not drawn
 */
function pptxChartKind(el) {
  switch (el.chartType) {
    case 'barChart':
    case 'bar3DChart':
      return 'bar';
    case 'lineChart':
    case 'line3DChart':
      return 'line';
    case 'areaChart':
    case 'area3DChart':
      return 'area';
    case 'pieChart':
    case 'pie3DChart':
      return 'pie';
    case 'doughnutChart':
      return 'doughnut';
    case 'scatterChart':
      return 'scatter';
    default:
      return '';
  }
}

/**
 * @param {PptxEl} el
 */
function pptxChartName(el) {
  if ((el.chartType === 'barChart' || el.chartType === 'bar3DChart') && el.barDir !== 'bar') return el.chartType === 'barChart' ? 'Column chart' : '3-D column chart';
  return PPTX_CHART_NAMES[String(el.chartType)] || 'Chart';
}

/**
 * A chart: drawn by echarts once the slide is on screen (thumbnails show a light placeholder).
 * @param {PptxEl} el
 * @param {PptxBuildContext} ctx
 * @param {PptxMirror | null} mirror
 */
function pptxBuildChart(el, ctx, mirror) {
  const place = pptxPlace(el, mirror);
  const box = pptxBox(place, 'pptx-chart');
  const kind = pptxChartKind(el);
  if (!kind || ctx.thumb) {
    box.appendChild(pptxChartPlaceholder(el, !ctx.thumb, ctx.thumb));
    return box;
  }
  const chartTitle = typeof el.title === 'string' ? el.title.replace(/\s+/g, ' ').trim() : '';
  const host = h('div', { class: 'pptx-chart-host', role: 'img', 'aria-label': chartTitle ? `${pptxChartName(el)}: ${chartTitle}` : pptxChartName(el) }, h('span', { class: 'pptx-chart-loading' }, 'Loading chart…'));
  box.appendChild(host);
  ctx.charts.push({ el, host, kind, width: place.width * PPTX_PX_PER_PT, height: place.height * PPTX_PX_PER_PT, dark: ctx.dark });
  return box;
}

/**
 * Labelled box standing for a chart; with `withData`, a table of the chart's values.
 * @param {PptxEl} el
 * @param {boolean} withData
 * @param {boolean} thumb
 */
function pptxChartPlaceholder(el, withData, thumb) {
  const name = pptxChartName(el);
  return h(
    'div',
    { class: `pptx-chart-fallback${thumb ? ' pptx-chart-thumb' : ''}`, role: 'img', 'aria-label': name },
    h('div', { class: 'pptx-chart-fallback-title' }, icon(PPTX_ICONS.chart), thumb ? name : `${name} (not drawn by FileStudio)`),
    withData ? pptxChartDataTable(el) : null,
  );
}

/**
 * The chart's values as a small table (series × categories; scatter: X and Y columns).
 * @param {PptxEl} el
 */
function pptxChartDataTable(el) {
  const data = Array.isArray(el.data) ? el.data : [];
  /** @param {unknown} v */
  const cell = (v) => h('td', null, typeof v === 'number' ? (Number.isFinite(v) ? String(v) : '') : String(v ?? ''));
  const table = h('table', { class: 'pptx-chart-data' });
  if (data.length && Array.isArray(data[0])) {
    // Scatter / bubble: [xs, ys1, ys2, …]
    const columns = data.map((_, i) => (i === 0 ? 'X' : data.length > 2 ? `Y${i}` : 'Y'));
    table.appendChild(h('thead', null, h('tr', null, columns.map((c) => h('th', null, c)))));
    const length = Math.min(200, Math.max(...data.map((col) => (Array.isArray(col) ? col.length : 0))));
    const body = h('tbody');
    for (let r = 0; r < length; r++) body.appendChild(h('tr', null, data.map((col) => cell(Array.isArray(col) ? col[r] : ''))));
    table.appendChild(body);
    return h('div', { class: 'pptx-chart-data-wrap' }, table);
  }
  const categories = pptxChartCategories(data);
  table.appendChild(h('thead', null, h('tr', null, h('th', null, ''), categories.slice(0, 50).map((c) => h('th', null, c)))));
  const body = h('tbody');
  data.slice(0, 50).forEach((series, i) => {
    const values = Array.isArray(series?.values) ? series.values : [];
    body.appendChild(h('tr', null, h('th', null, pptxSeriesName(series, i)), values.slice(0, 50).map((/** @type {any} */ v) => cell(v?.y))));
  });
  table.appendChild(body);
  return h('div', { class: 'pptx-chart-data-wrap' }, table);
}

/**
 * Category labels of a chart, from its first series.
 * @param {any[]} data pptxtojson ChartItem[]
 * @returns {string[]}
 */
function pptxChartCategories(data) {
  const first = data.find((s) => Array.isArray(s?.values) && s.values.length);
  if (!first) return [];
  const labels = first.xlabels && typeof first.xlabels === 'object' ? first.xlabels : {};
  return first.values.map((/** @type {any} */ v, /** @type {number} */ i) => {
    const label = labels[v?.x] ?? labels[i];
    return label !== undefined && label !== null ? String(label) : String(i + 1);
  });
}

/**
 * @param {any} series
 * @param {number} i
 */
function pptxSeriesName(series, i) {
  const key = series?.key;
  return typeof key === 'string' && key.trim() ? key : `Series ${i + 1}`;
}

/** @returns {Promise<typeof import('echarts')>} */
function pptxLoadEcharts() {
  if (!pptxEchartsPromise) {
    pptxEchartsPromise = import('echarts').catch((err) => {
      pptxEchartsPromise = null; // try again with the next slide
      throw err;
    });
  }
  return pptxEchartsPromise;
}

/**
 * Draws the charts of the main slide (svg renderer: stays sharp under the slide's CSS scale).
 * @param {PptxChartJob[]} jobs
 * @param {() => boolean} isCurrent false once another slide replaced this one
 */
async function pptxRunCharts(jobs, isCurrent) {
  /** @type {typeof import('echarts')} */
  let echarts;
  try {
    echarts = await pptxLoadEcharts();
  } catch (err) {
    logError('Could not load the chart library', err);
    if (isCurrent()) for (const job of jobs) job.host.replaceChildren(pptxChartPlaceholder(job.el, true, false));
    return;
  }
  if (!isCurrent()) return;
  for (const job of jobs) {
    try {
      job.host.replaceChildren();
      const chart = echarts.init(job.host, null, {
        renderer: 'svg',
        width: Math.max(1, Math.round(job.width)),
        height: Math.max(1, Math.round(job.height)),
      });
      pptxState.charts.push(chart);
      chart.setOption(pptxChartOption(job));
    } catch (err) {
      logError(`Could not draw a chart on slide ${pptxState.current + 1}`, err);
      job.host.replaceChildren(pptxChartPlaceholder(job.el, true, false));
    }
  }
}

/**
 * echarts option of a chart (Office-like look: grey text, light grid lines, legend at the bottom).
 * @param {PptxChartJob} job
 * @returns {any}
 */
function pptxChartOption(job) {
  const el = job.el;
  const fg = job.dark ? '#D9D9D9' : '#595959';
  const gridColor = job.dark ? 'rgba(255, 255, 255, 0.18)' : '#D9D9D9';
  const axisColor = job.dark ? '#A6A6A6' : '#BFBFBF';
  const deckPalette = (pptxState.deck?.themeColors ?? []).map(pptxColor).filter(Boolean);
  const basePalette = deckPalette.length ? deckPalette : PPTX_DEFAULT_PALETTE;
  const chartColors = Array.isArray(el.colors) ? el.colors : [];
  /** @param {number} i */
  const colorAt = (i) => pptxColor(chartColors[i]) || basePalette[i % basePalette.length];
  const data = Array.isArray(el.data) ? el.data : [];
  // Chart settings read from the chart part (PptxChartExtras); a chart without them keeps the defaults.
  const fontPt = pptxNum(el.fontSize);
  const fontPx = fontPt > 0 ? pptxR(clamp(fontPt, 4, 72) * PPTX_PX_PER_PT) : 0;
  const textStyle = { color: fg, fontSize: fontPx || 13, fontFamily: PPTX_SANS_FALLBACK };
  const option = /** @type {Record<string, any>} */ ({
    animation: false,
    textStyle,
    tooltip: { trigger: 'item', confine: true },
  });
  const title = typeof el.title === 'string' ? el.title.trim() : '';
  const titlePt = pptxNum(el.titleSize);
  const titlePx = titlePt > 0 ? pptxR(clamp(titlePt, 4, 96) * PPTX_PX_PER_PT) : pptxR((fontPx || 13) * 1.2);
  const titleH = title ? Math.ceil(titlePx * 1.3 * title.split('\n').length) + 10 : 0;
  if (title) option.title = { text: title, left: 'center', top: 6, textStyle: { color: fg, fontSize: titlePx, fontWeight: 'normal' } };
  const legendPos = typeof el.legend === 'string' ? el.legend : '';
  const legendFont = fontPx || 12;
  const legend = { textStyle: { color: fg, fontSize: legendFont }, icon: 'rect', itemWidth: 10, itemHeight: 10 };
  /**
   * Legend of the chart (null: none) and the room it takes: PowerPoint's position when the chart part gives one,
   * else at the bottom when there is more than one series.
   * @param {string[]} names
   * @param {boolean} many
   */
  const legendFor = (names, many) => {
    if (legendPos === 'none' || (!legendPos && !many)) return null;
    const pos = legendPos || 'b';
    const vertical = pos === 'l' || pos === 'r' || pos === 'tr';
    const longest = Math.max(0, ...names.map((n) => String(n).length));
    const width = Math.ceil(26 + longest * legendFont * 0.55);
    /** @type {Record<string, any>} */
    const box = { ...legend, data: names };
    if (pos === 't') Object.assign(box, { top: titleH + 4 });
    else if (pos === 'b') Object.assign(box, { bottom: 4 });
    else Object.assign(box, { orient: 'vertical', top: pos === 'tr' ? titleH + 4 : 'middle', [pos === 'l' ? 'left' : 'right']: 8 });
    const room = vertical ? { side: pos === 'l' ? 'left' : 'right', size: width + 8 } : { side: pos === 't' ? 'top' : 'bottom', size: Math.ceil(legendFont * 1.4) + 14 };
    return { box, room };
  };
  /** @param {{ box: any, room: { side: string, size: number } } | null} withLegend */
  const gridFor = (withLegend) => {
    /** @type {Record<string, any>} */
    const g = { left: 12, right: 16, top: 16 + titleH, bottom: 12, containLabel: true };
    if (withLegend) g[withLegend.room.side] += withLegend.room.size;
    return g;
  };
  const gridlines = el.gridlines !== false;
  /**
   * @param {boolean} percent
   * @param {unknown} [format] Excel number format code of the axis
   */
  const valueAxis = (percent, format) => ({
    type: 'value',
    max: percent ? 100 : undefined,
    axisLabel: { color: fg, fontSize: fontPx || undefined, formatter: percent ? '{value}%' : pptxNumberFormatter(format) },
    axisLine: { show: false },
    splitLine: { show: gridlines, lineStyle: { color: gridColor } },
  });
  const dataLabels = Array.isArray(el.dataLabels) ? el.dataLabels : [];
  /**
   * Data labels of series `i` (PptxDataLabels), as an echarts label; undefined when the series shows none.
   * @param {number} i
   * @param {string} position
   * @param {(p: any) => number} valueOf the point's own value (before percent stacking)
   * @param {string} seriesName
   */
  const labelFor = (i, position, valueOf, seriesName) => {
    const spec = dataLabels[i];
    if (!spec || typeof spec !== 'object') return undefined;
    const format = pptxNumberFormatter(spec.format) ?? ((/** @type {number} */ v) => String(pptxR(v, 1e6)));
    return {
      show: true,
      position,
      color: fg,
      fontSize: fontPx || 12,
      formatter: (/** @type {any} */ p) => {
        const parts = [];
        if (spec.series) parts.push(seriesName);
        if (spec.category) parts.push(String(p.name ?? ''));
        if (spec.value) {
          const v = valueOf(p);
          if (Number.isFinite(v)) parts.push(format(v));
        }
        if (spec.percent && Number.isFinite(p.percent)) parts.push(`${Math.round(p.percent)}%`);
        return parts.join(', ');
      },
    };
  };

  if (job.kind === 'pie' || job.kind === 'doughnut') {
    const series = data[0];
    const categories = pptxChartCategories(data);
    const values = Array.isArray(series?.values) ? series.values : [];
    const hole = clamp(parseFloat(String(el.holeSize)) || 50, 10, 90);
    const pieLegend = legendFor(categories, true);
    if (pieLegend) option.legend = pieLegend.box;
    const side = pieLegend?.room.side;
    const radius = title || side === 'top' ? 62 : 70;
    const name = pptxSeriesName(series, 0);
    option.series = [
      {
        type: 'pie',
        name,
        radius: job.kind === 'doughnut' ? [`${pptxR((radius * hole) / 100)}%`, `${radius}%`] : `${radius}%`,
        center: [side === 'right' ? '42%' : side === 'left' ? '58%' : '50%', side === 'top' || title ? '54%' : '46%'],
        label: labelFor(0, 'inside', (p) => Number(p.value), name) ?? { show: false },
        itemStyle: { borderColor: job.dark ? '#262626' : '#FFFFFF', borderWidth: 1 },
        data: values.map((/** @type {any} */ v, /** @type {number} */ i) => ({
          name: categories[i] ?? String(i + 1),
          value: Number.isFinite(v?.y) ? v.y : 0,
          itemStyle: { color: colorAt(i) },
        })),
      },
    ];
    return option;
  }

  if (job.kind === 'scatter') {
    const xs = Array.isArray(data[0]) ? data[0] : [];
    const names = Array.isArray(el.seriesNames) ? el.seriesNames : [];
    const series = data.slice(1).map((ys, i) => {
      const name = typeof names[i] === 'string' && names[i].trim() ? names[i] : data.length > 2 ? `Series ${i + 1}` : 'Series 1';
      return {
        type: 'scatter',
        name,
        symbolSize: 8,
        itemStyle: { color: colorAt(i) },
        label: labelFor(i, 'right', (p) => Number(Array.isArray(p.value) ? p.value[1] : p.value), name),
        data: xs.map((/** @type {number} */ x, /** @type {number} */ j) => [x, Array.isArray(ys) ? ys[j] : null]),
      };
    });
    const scatterLegend = legendFor(
      series.map((s) => s.name),
      series.length > 1,
    );
    if (scatterLegend) option.legend = scatterLegend.box;
    option.grid = gridFor(scatterLegend);
    option.xAxis = { ...valueAxis(false), axisLine: { show: true, lineStyle: { color: axisColor } } };
    option.yAxis = valueAxis(false, el.valueFormat);
    option.series = series;
    return option;
  }

  // bar / line / area: categories × series
  const categories = pptxChartCategories(data);
  const grouping = String(el.grouping || '');
  const stacked = grouping === 'stacked' || grouping === 'percentStacked';
  const percent = grouping === 'percentStacked';
  /** @type {(number | null)[][]} */
  const rows = data.map((series) =>
    (Array.isArray(series?.values) ? series.values : []).map((/** @type {any} */ v) => (Number.isFinite(v?.y) ? v.y : null)),
  );
  const raw = rows.map((row) => row.slice());
  if (percent) {
    const totals = categories.map((_, c) => rows.reduce((sum, row) => sum + Math.abs(row[c] ?? 0), 0));
    rows.forEach((row) => row.forEach((v, c) => (row[c] = v === null || !totals[c] ? v : pptxR((v / totals[c]) * 100, 100))));
  }
  const horizontal = job.kind === 'bar' && el.barDir === 'bar';
  // A combo chart (PptxChartExtras.seriesTypes): each series keeps its own plot type and value axis.
  const seriesTypes = Array.isArray(el.seriesTypes) ? el.seriesTypes : [];
  const secondaryOf = Array.isArray(el.secondary) ? el.secondary : [];
  const kindOf = (/** @type {number} */ i) => (typeof seriesTypes[i] === 'string' ? pptxChartKind({ chartType: seriesTypes[i] }) : '') || job.kind;
  const kinds = data.map((_, i) => kindOf(i));
  const hasSecondary = data.some((_, i) => secondaryOf[i] === true);
  // Like PowerPoint: bar and line points sit between the tick marks, area charts reach the plot edges.
  const edgeToEdge = kinds.length > 0 && kinds.every((k) => k === 'area');
  const categoryAxis = {
    type: 'category',
    data: categories,
    boundaryGap: !edgeToEdge,
    axisLine: { lineStyle: { color: axisColor } },
    axisTick: { show: false },
    axisLabel: { color: fg, fontSize: fontPx || undefined },
  };
  const names = data.map((series, i) => pptxSeriesName(series, i));
  // Horizontal bars: PowerPoint lists the legend in reverse too (Series 3, 2, 1), like the bars from the top.
  const barLegend = legendFor(horizontal ? [...names].reverse() : names, data.length > 1);
  if (barLegend) option.legend = barLegend.box;
  // The last category label of an edge-to-edge axis is centred on the plot's right edge: leave room for it.
  const plotGrid = gridFor(barLegend);
  if (edgeToEdge && !(barLegend && barLegend.room.side === 'right')) plotGrid.right = 40;
  option.grid = plotGrid;
  const valueAxes = [valueAxis(percent, el.valueFormat)];
  if (hasSecondary) valueAxes.push({ ...valueAxis(false, el.valueFormat2), splitLine: { show: false, lineStyle: { color: gridColor } } });
  option.xAxis = horizontal ? valueAxes : categoryAxis;
  option.yAxis = horizontal ? categoryAxis : valueAxes;
  const series = data.map((_, i) => {
    const kind = kinds[i];
    const secondary = secondaryOf[i] === true;
    const label = labelFor(
      i,
      kind === 'bar' ? (stacked ? 'inside' : horizontal ? 'right' : 'top') : 'top',
      (p) => Number(raw[i]?.[p.dataIndex]),
      names[i],
    );
    const base = {
      name: names[i],
      data: rows[i],
      stack: stacked ? `total-${kind}-${secondary ? 2 : 1}` : undefined,
      itemStyle: { color: colorAt(i) },
      label,
      [horizontal ? 'xAxisIndex' : 'yAxisIndex']: secondary ? 1 : 0,
    };
    if (kind === 'bar') return { ...base, type: 'bar', barMaxWidth: 64 };
    if (kind === 'area') {
      return { ...base, type: 'line', showSymbol: false, lineStyle: { width: 1, color: colorAt(i) }, areaStyle: { color: colorAt(i), opacity: stacked ? 1 : 0.85 } };
    }
    return { ...base, type: 'line', showSymbol: el.marker === true || !!label, symbolSize: 7, lineStyle: { width: 3, color: colorAt(i) } };
  });
  // Horizontal bars: PowerPoint puts series 1 nearest the category axis (lowest in each group); echarts draws the
  // series of a vertical category axis top-down, so they are given in reverse.
  option.series = horizontal ? series.reverse() : series;
  return option;
}

/**
 * Formatter for an Excel number format code ('"₹"#,##0.00', '0%', '0.0,"K"', …) as chart axes and data labels use
 * them: literal text, currency, percent, decimals, thousands separators and scaling. Dates and other codes fall back
 * to the plain number. Undefined for General / no format.
 * @param {unknown} code
 * @returns {((value: number) => string) | undefined}
 */
function pptxNumberFormatter(code) {
  if (typeof code !== 'string' || !code.trim() || /^general$/i.test(code.trim())) return undefined;
  /** @type {string[]} */
  const sections = [''];
  for (const m of code.matchAll(/"[^"]*"|\\.|\[[^\]]*\]|;|[^"\\[;]+/g)) {
    if (m[0] === ';') sections.push('');
    else sections[sections.length - 1] += m[0];
  }
  /**
   * @param {string} section
   * @returns {((abs: number) => string) | null}
   */
  const compile = (section) => {
    let prefix = '';
    let suffix = '';
    let integer = '';
    let fraction = '';
    let inFraction = false;
    let seenDigit = false;
    let percent = 0;
    let scale = 0;
    let date = false;
    for (const m of section.matchAll(/"([^"]*)"|\\(.)|\[\$([^\]-]*)[^\]]*\]|\[[^\]]*\]|_.|\*.|([0#?])|(\.)|(,)|(%)|([eE][+-])|(.)/gu)) {
      const [, quoted, escaped, currency, digit, dot, comma, pct, exp, other] = m;
      /** @type {string | undefined} */
      let literal = quoted ?? escaped ?? currency;
      if (digit) {
        if (inFraction) fraction += digit;
        else integer += digit;
        seenDigit = true;
        suffix = '';
        scale = 0;
        continue;
      }
      if (dot && !inFraction) {
        inFraction = true;
        seenDigit = true;
        continue;
      }
      if (comma) {
        // Between digits: thousands separator; after the last digit: divides by 1000 (counted in `scale`).
        if (seenDigit && !inFraction) integer += ',';
        if (seenDigit) scale++;
        continue;
      }
      if (pct) {
        percent++;
        literal = '%';
      }
      if (exp) return null;
      if (other !== undefined) {
        if (/[ymdhsAa]/.test(other)) date = true;
        literal = other;
      }
      if (m[0].startsWith('_')) literal = ' ';
      if (literal === undefined) continue;
      if (seenDigit) suffix += literal;
      else prefix += literal;
    }
    if (date || (!integer && !fraction && !seenDigit)) return date ? null : () => `${prefix}${suffix}`;
    const grouped = /[0#?],[0#?]/.test(integer);
    const minInt = (integer.replace(/,/g, '').match(/0/g) ?? []).length;
    const maxDec = fraction.length;
    const minDec = (fraction.match(/0/g) ?? []).length;
    return (abs) => {
      const value = (abs * 100 ** percent) / 1000 ** scale;
      let [int, dec = ''] = value.toFixed(maxDec).split('.');
      while (dec.length > minDec && dec.endsWith('0')) dec = dec.slice(0, -1);
      if (int === '0' && minInt === 0) int = '';
      else if (int.length < minInt) int = int.padStart(minInt, '0');
      if (grouped) int = int.replace(/\B(?=(\d{3})+(?!\d))/g, ',');
      return `${prefix}${int}${dec ? `.${dec}` : ''}${suffix}`;
    };
  };
  const positive = compile(sections[0]);
  const negative = sections.length > 1 && sections[1] !== '' ? compile(sections[1]) : null;
  const zero = sections.length > 2 && sections[2] !== '' ? compile(sections[2]) : null;
  if (!positive) return undefined;
  return (value) => {
    if (!Number.isFinite(value)) return '';
    if (value === 0 && zero) return zero(0);
    if (value < 0) return negative ? negative(-value) : `-${positive(-value)}`;
    return positive(value);
  };
}

// ----- PPTX: VALUES -----

/**
 * Finite number or `fallback`.
 * @param {unknown} value
 * @param {number} [fallback]
 */
function pptxNum(value, fallback = 0) {
  const n = typeof value === 'number' ? value : typeof value === 'string' && value.trim() ? Number(value) : NaN;
  return Number.isFinite(n) ? n : fallback;
}

/**
 * Rounds for CSS / SVG output.
 * @param {number} value
 * @param {number} [precision] 100 = two decimals
 */
function pptxR(value, precision = 100) {
  const n = Math.round(value * precision) / precision;
  return Object.is(n, -0) ? 0 : n;
}

function pptxNextId() {
  pptxUid += 1;
  return `pptx-${pptxUid}`;
}

const PPTX_COLOR_RE = /^(?:#(?:[0-9a-f]{3,4}|[0-9a-f]{6}|[0-9a-f]{8})|(?:rgba?|hsla?)\([\d\s.,%+-]*\)|[a-z]{3,24})$/i;

/**
 * A colour from the deck if it is a plain colour value (hex, rgb[a](), hsl[a](), a colour name), else ''.
 * Never a url(…) or a CSS keyword that inherits.
 * @param {unknown} value
 */
function pptxColor(value) {
  const s = typeof value === 'string' ? value.trim() : '';
  if (!s || !PPTX_COLOR_RE.test(s) || /^(?:inherit|initial|unset|revert|currentcolor|none)$/i.test(s)) return '';
  return s;
}

/**
 * [r, g, b, a] (0–255, a 0–1) of a hex colour, null for other notations.
 * @param {string} color
 * @returns {number[] | null}
 */
function pptxRgba(color) {
  const m = /^#([0-9a-f]+)$/i.exec(color);
  if (!m) return null;
  let hex = m[1];
  if (hex.length === 3 || hex.length === 4) hex = hex.replace(/./g, (c) => c + c);
  if (hex.length !== 6 && hex.length !== 8) return null;
  const n = (/** @type {number} */ i) => Number.parseInt(hex.slice(i, i + 2), 16);
  return [n(0), n(2), n(4), hex.length === 8 ? n(6) / 255 : 1];
}

/**
 * `a` × amount + `b` × (1 - amount) (hex colours; otherwise `a`).
 * @param {string} a
 * @param {string} b
 * @param {number} amount
 */
function pptxMixColors(a, b, amount) {
  const ca = pptxRgba(a);
  const cb = pptxRgba(b);
  if (!ca || !cb) return a;
  const mix = (/** @type {number} */ i) => Math.round(ca[i] * amount + cb[i] * (1 - amount));
  return `rgb(${mix(0)}, ${mix(1)}, ${mix(2)})`;
}

/**
 * Approximate luminance 0–1 of a hex colour (null if unknown or mostly transparent).
 * @param {string} color
 * @returns {number | null}
 */
function pptxLuminance(color) {
  const c = color ? pptxRgba(color) : null;
  if (!c || c[3] < 0.5) return null;
  return (0.2126 * c[0] + 0.7152 * c[1] + 0.0722 * c[2]) / 255;
}

/**
 * The value if it is a base64 data: URI of an image (pictures are never loaded from anywhere else), else ''.
 * @param {unknown} value
 */
function pptxImageUri(value) {
  if (typeof value !== 'string' || value.length < 24) return '';
  return /^data:image\/[a-z0-9.+-]+;base64,[a-z0-9+/=\r\n]*$/i.test(value) ? value : '';
}

/**
 * SVG element builder (attributes with null / undefined / false are skipped).
 * @param {string} tag
 * @param {Record<string, string | number | boolean | null | undefined> | null} [attrs]
 * @param {...(Node | null)} children
 * @returns {SVGElement}
 */
function pptxSvg(tag, attrs, ...children) {
  const el = /** @type {SVGElement} */ (document.createElementNS(PPTX_SVG_NS, tag));
  if (attrs) {
    for (const [key, value] of Object.entries(attrs)) {
      if (value === null || value === undefined || value === false) continue;
      el.setAttribute(key, String(value));
    }
  }
  for (const child of children) if (child) el.appendChild(child);
  return el;
}
