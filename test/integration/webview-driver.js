// Drives the REAL webview from inside the test VS Code: mouse and key presses over the Chrome DevTools Protocol, sent to
// the workbench page, so they take the same way as a user's (VS Code's own key handling included). runTest.js starts
// VS Code with a private debugging pipe (no TCP port) and serves it at the local socket FS_IT_CDP.
'use strict';
const net = require('node:net');
const { waitFor } = require('./helpers');

/** Virtual key codes of the named keys the tests press. */
const KEYS = { Enter: 13, Escape: 27, Tab: 9, Insert: 45, Delete: 46, Backspace: 8, ArrowLeft: 37, ArrowUp: 38, ArrowRight: 39, ArrowDown: 40, Home: 36, End: 35, F2: 113, F3: 114, F5: 116, F6: 117, F10: 121, ' ': 32 };
const MODS = { Alt: [1, 18], Control: [2, 17], Shift: [8, 16] };

function connect(path) {
  const socket = net.connect(path);
  const waiting = new Map();
  const contexts = new Map(); // `${sessionId}:${contextId}` -> { sessionId, contextId }
  let nextId = 0;
  let parts = [];
  const send = (method, params = {}, sessionId) =>
    new Promise((resolve, reject) => {
      const id = ++nextId;
      const timer = setTimeout(() => {
        waiting.delete(id);
        reject(new Error(`CDP ${method}: no answer in 20 s`));
      }, 20_000);
      waiting.set(id, { resolve, reject, timer, method });
      socket.write(JSON.stringify({ id, method, params, ...(sessionId ? { sessionId } : {}) }) + '\0');
    });
  const watch = async (sessionId) => {
    await send('Runtime.enable', {}, sessionId);
    await send('Target.setAutoAttach', { autoAttach: true, waitForDebuggerOnStart: false, flatten: true }, sessionId);
  };
  const onMessage = (msg) => {
    if (msg.id) {
      const w = waiting.get(msg.id);
      if (!w) return;
      waiting.delete(msg.id);
      clearTimeout(w.timer);
      if (msg.error) w.reject(new Error(`CDP ${w.method}: ${msg.error.message}`));
      else w.resolve(msg.result);
      return;
    }
    const p = msg.params;
    if (msg.method === 'Target.attachedToTarget' && ['iframe', 'page'].includes(p.targetInfo.type)) watch(p.sessionId).catch(() => {});
    else if (msg.method === 'Page.screencastFrame') send('Page.screencastFrameAck', { sessionId: p.sessionId }, msg.sessionId).catch(() => {});
    else if (msg.method === 'Runtime.executionContextCreated') contexts.set(`${msg.sessionId}:${p.context.id}`, { sessionId: msg.sessionId, contextId: p.context.id });
    else if (msg.method === 'Runtime.executionContextDestroyed') contexts.delete(`${msg.sessionId}:${p.executionContextId}`);
    else if (msg.method === 'Runtime.executionContextsCleared' || msg.method === 'Target.detachedFromTarget') {
      const gone = msg.method === 'Target.detachedFromTarget' ? p.sessionId : msg.sessionId;
      for (const [key, c] of contexts) if (c.sessionId === gone) contexts.delete(key);
    }
  };
  socket.on('data', (chunk) => {
    for (let at = chunk.indexOf(0); at >= 0; at = chunk.indexOf(0)) {
      parts.push(chunk.subarray(0, at));
      onMessage(JSON.parse(Buffer.concat(parts).toString('utf8')));
      parts = [];
      chunk = chunk.subarray(at + 1);
    }
    parts.push(chunk);
  });
  const evaluate = async (ctx, fn, args = []) => {
    const r = await send('Runtime.evaluate', { expression: `(${fn})(...${JSON.stringify(args)})`, contextId: ctx.contextId, awaitPromise: true, returnByValue: true }, ctx.sessionId);
    if (r.exceptionDetails) throw new Error(`in the webview: ${r.exceptionDetails.exception?.description ?? r.exceptionDetails.text}`);
    return r.result.value;
  };
  return { socket, send, watch, contexts, evaluate };
}

/** Runs in the page: installs `window.__t`, what the tests read from the grid. */
function installPageHelpers() {
  if (window.__t) return;
  const shown = (sel) => [...document.querySelectorAll(sel)].filter((e) => e.style.display !== 'none' && e.offsetParent !== null);
  const box = (e) => {
    const r = e.getBoundingClientRect();
    return { x: r.left, y: r.top, r: r.right, b: r.bottom, cx: r.left + r.width / 2, cy: r.top + r.height / 2, w: r.width, h: r.height };
  };
  const named = (sel, label) => shown(sel).find((e) => [e.getAttribute('aria-label'), e.querySelector('.fv-menu-label')?.textContent, e.textContent].includes(label));
  window.__csp = [];
  document.addEventListener('securitypolicyviolation', (e) => window.__csp.push(`${e.violatedDirective} ${e.blockedURI}`));
  window.__t = {
    box: (sel, label) => {
      const e = label == null ? shown(sel)[0] : named(sel, label);
      if (e) e.scrollIntoView({ block: 'nearest', inline: 'nearest' });
      return e ? box(e) : null;
    },
    cell: (col, row) => {
      const c = shown('.fv-ch').find((e) => e.textContent === col);
      const r = shown('.fv-rh').find((e) => e.textContent === String(row));
      if (!c || !r) return null;
      const [a, b] = [box(c), box(r)];
      return { ...a, y: b.y, b: b.b, cy: b.cy, h: b.h };
    },
    labels: (sel) => shown(sel).map((e) => e.getAttribute('aria-label') || e.querySelector('.fv-menu-label')?.textContent || e.textContent),
    text: (sel) => shown(sel)[0]?.textContent ?? null,
    /** Cell texts drawn on the screen (what the user sees), row by row. */
    grid: (cols, rows) => {
      const cells = shown('.fv-c').map((e) => ({ t: e.textContent, b: box(e) }));
      return rows.map((r) =>
        cols.map((c) => {
          const at = window.__t.cell(c, r);
          if (!at) return null;
          // The left or right edge says which cell a text belongs to (long texts run over their neighbours).
          return cells.find((k) => Math.abs(k.b.y - at.y) < 2 && (Math.abs(k.b.x - at.x) < 2 || Math.abs(k.b.r - at.r) < 2))?.t ?? '';
        }),
      );
    },
  };
}

let link;
/** The connection to the test VS Code (made once per run). */
async function connection() {
  if (link) return link;
  if (!process.env.FS_IT_CDP) throw new Error('FS_IT_CDP is not set: run the tests with `npm run test:integration`');
  const cdp = connect(process.env.FS_IT_CDP);
  await new Promise((resolve, reject) => cdp.socket.once('connect', resolve).once('error', reject));
  const page = await waitFor(async () => (await cdp.send('Target.getTargets')).targetInfos.find((t) => t.type === 'page' && /workbench/.test(t.url)), { message: 'the workbench page' });
  const { sessionId } = await cdp.send('Target.attachToTarget', { targetId: page.targetId, flatten: true });
  await cdp.watch(sessionId);
  await cdp.send('Emulation.setFocusEmulationEnabled', { enabled: true }, sessionId);
  // heavy.js hides the test window, and a hidden window draws one frame a second: a screencast keeps it at full speed.
  await cdp.send('Page.enable', {}, sessionId);
  await cdp.send('Page.startScreencast', { format: 'jpeg', quality: 1, maxWidth: 16, maxHeight: 16 }, sessionId);
  link = { ...cdp, page: sessionId };
  return link;
}

/**
 * Waits until the page of a Markdown view shows its text and has nothing left to do. A change to another editor asks the
 * page for typing it still holds and is refused when no answer comes in a second (a user clicks in a page that is ready).
 */
async function markdownIdle() {
  const cdp = await connection();
  const idle = async () => {
    if (!document.querySelector('.md-article, .md-wysiwyg, .md-text')) return false;
    await new Promise((r) => requestAnimationFrame(() => requestIdleCallback(r)));
    return true;
  };
  await waitFor(
    async () => {
      const views = [...cdp.contexts.values()].filter((c) => c.sessionId !== cdp.page);
      const late = () => new Promise((resolve) => setTimeout(resolve, 5000, false)); // no answer: the frame went away
      return (await Promise.all(views.map((c) => Promise.race([cdp.evaluate(c, idle).catch(() => false), late()])))).includes(true);
    },
    { timeout: 30_000, message: 'the Markdown page to be idle' },
  );
}

/**
 * The one open FileStudio editor. Coordinates are those of the webview.
 * @param {() => boolean} [shows] runs in the page: is it the right one? Default: it shows a grid.
 * @param {number} [step] the mouse looks for the page in steps of this width: large when it is not in the first column.
 * @param {boolean} [last] of several views on the screen, the one that was opened last
 */
async function gridDriver(shows = () => !!document.querySelector('.fv-scroller .fv-ch') && document.visibilityState !== undefined, step = 1, last = false) {
  const cdp = await connection();
  const frame = async () => {
    const { result } = await cdp.send(
      'Runtime.evaluate',
      {
        expression: `(() => { const r = [...document.querySelectorAll('iframe.webview')].map((f) => [f, f.getBoundingClientRect()]).${last ? 'findLast' : 'find'}(([f, r]) => r.width > 0 && getComputedStyle(f).visibility !== 'hidden')?.[1]; return r && { x: r.left, y: r.top }; })()`,
        returnByValue: true,
      },
      cdp.page,
    );
    if (!result.value) throw new Error('no webview is shown');
    return result.value;
  };
  let mods = 0;
  const mouse = async (type, x, y, extra = {}) => {
    const f = await frame();
    await cdp.send('Input.dispatchMouseEvent', { type, x: f.x + x, y: f.y + y, modifiers: mods, ...extra }, cdp.page);
  };
  /** Runs in the page: did it see the mouse since the last question? */
  const sawMouse = () => {
    if (window.__sawMouse === undefined) window.addEventListener('mousemove', () => (window.__sawMouse = true), true);
    const saw = window.__sawMouse === true;
    window.__sawMouse = false;
    return saw;
  };
  // The view that sees the mouse is the one on the screen. On a slow machine the page of the editor closed before still
  // answers for a while, and a new frame gets input only after VS Code has drawn it.
  let x = 200;
  const ctx = await waitFor(
    async () => {
      const views = [...cdp.contexts.values()].filter((c) => c.sessionId !== cdp.page);
      const late = () => new Promise((resolve) => setTimeout(resolve, 2000, false)); // no answer: the frame went away
      const look = async (c) => (await cdp.evaluate(c, shows)) && cdp.evaluate(c, sawMouse);
      const ask = () => Promise.all(views.map((c) => Promise.race([look(c).catch(() => false), late()])));
      await ask();
      await mouse('mouseMoved', (x = (x + step) % 2000), 200).catch(() => {}); // no webview is shown yet
      const saw = await ask();
      return views[saw.indexOf(true)];
    },
    { timeout: 40_000, message: 'a view that sees the mouse' },
  );
  await cdp.evaluate(ctx, installPageHelpers);
  const need = async (what, ...args) => waitFor(() => cdp.evaluate(ctx, (w, a) => window.__t[w](...a), [what, args]), { message: `${what} ${JSON.stringify(args)}` });
  const t = {
    eval: (fn, ...args) => cdp.evaluate(ctx, fn, args),
    need,
    box: (sel, label) => t.eval((s, l) => window.__t.box(s, l), sel, label),
    labels: (sel) => t.eval((s) => window.__t.labels(s), sel),
    text: (sel) => t.eval((s) => window.__t.text(s), sel),
    grid: (cols, rows) => t.eval((c, r) => window.__t.grid(c, r), cols, rows),
    status: () => t.eval(() => document.querySelector('.fv-status-msg')?.textContent ?? ''),
    /** One key with its modifiers: 'a', 'Enter', 'Control+b', 'Shift+F10'. */
    async press(combo) {
      const names = combo.split('+');
      const key = names.pop().replace('Plus', '+');
      for (const m of names) {
        mods |= MODS[m][0];
        await cdp.send('Input.dispatchKeyEvent', { type: 'rawKeyDown', key: m, code: `${m}Left`, windowsVirtualKeyCode: MODS[m][1], modifiers: mods }, cdp.page);
      }
      const vk = KEYS[key] ?? (/^[a-z0-9]$/i.test(key) ? key.toUpperCase().charCodeAt(0) : 0);
      const code = KEYS[key] ? (key === ' ' ? 'Space' : key) : /^[a-z]$/i.test(key) ? `Key${key.toUpperCase()}` : /^\d$/.test(key) ? `Digit${key}` : '';
      const text = mods & 3 ? undefined : key === 'Enter' ? '\r' : KEYS[key] && key !== ' ' ? undefined : key;
      const base = { key, code, windowsVirtualKeyCode: vk, modifiers: mods };
      await cdp.send('Input.dispatchKeyEvent', { type: text ? 'keyDown' : 'rawKeyDown', ...base, ...(text ? { text, unmodifiedText: text } : {}) }, cdp.page);
      await cdp.send('Input.dispatchKeyEvent', { type: 'keyUp', ...base }, cdp.page);
      for (const m of names.reverse()) {
        mods &= ~MODS[m][0];
        await cdp.send('Input.dispatchKeyEvent', { type: 'keyUp', key: m, code: `${m}Left`, windowsVirtualKeyCode: MODS[m][1], modifiers: mods }, cdp.page);
      }
    },
    async type(text) {
      for (const ch of text) await t.press(ch === '+' ? 'Plus' : ch);
    },
    async clickAt(p, { button = 'left', count = 1, shift = false } = {}) {
      if (shift) mods |= 8;
      await mouse('mouseMoved', p.cx, p.cy);
      for (let n = 1; n <= count; n++) {
        await mouse('mousePressed', p.cx, p.cy, { button, buttons: button === 'left' ? 1 : 2, clickCount: n });
        await mouse('mouseReleased', p.cx, p.cy, { button, buttons: 0, clickCount: n });
      }
      if (shift) mods &= ~8;
    },
    async click(sel, label, opts) {
      await t.clickAt(await need('box', sel, label), opts);
    },
    async cell(col, row, opts) {
      await t.clickAt(await need('cell', col, row), opts);
    },
    async drag(from, to, { alt = false } = {}) {
      if (alt) mods |= 1;
      await mouse('mouseMoved', from.cx, from.cy);
      await mouse('mousePressed', from.cx, from.cy, { button: 'left', buttons: 1, clickCount: 1 });
      for (let i = 1; i <= 5; i++) await mouse('mouseMoved', from.cx + ((to.cx - from.cx) * i) / 5, from.cy + ((to.cy - from.cy) * i) / 5, { button: 'left', buttons: 1 });
      await mouse('mouseReleased', to.cx, to.cy, { button: 'left', buttons: 0, clickCount: 1 });
      if (alt) mods &= ~1;
    },
    /** A toolbar control: in the bar, or in the More menu when the panel is too narrow for it. */
    async tool(label) {
      if (await t.box('.fv-toolbar button', label)) return t.click('.fv-toolbar button', label);
      await t.click('.fv-toolbar button', 'More tools');
      await t.menu(label);
    },
    menu: (label) => t.click('.fv-menu .fv-menu-item', label),
    async screenshot(file) {
      const { data } = await cdp.send('Page.captureScreenshot', { format: 'png' }, cdp.page);
      require('node:fs').writeFileSync(file, Buffer.from(data, 'base64'));
    },
  };
  return t;
}

module.exports = { connection, gridDriver, markdownIdle };
