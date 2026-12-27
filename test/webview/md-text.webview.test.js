// (0.2.4) Text edit: the Markdown source in the panel (CodeMirror). The mock host answers like MarkdownView: every edit is checked against the
// text of the file, so "the file" below is what the real TextDocument would have.
'use strict';
const assert = require('node:assert/strict');
const H = require('./harness');
const { mdHost } = require('./md-host');

const sleep = (ms) => new Promise((r) => setTimeout(r, ms));
const HOOKS = { before: (page) => page.evaluateOnNewDocument(() => (window.__fsTestHooks = {})) };
const DOC = ['---', 'title: Data', '---', '', '# Title', '', 'First paragraph with **bold** and a [link](https://example.com/).', '', '- one', '- two', '- three', '', '1. first', '2. second', '', '> quote', '', '```js', 'const a = 1;', '```', '', 'Last paragraph.', ''].join('\n');
const LONG = Array.from({ length: 80 }, (_, i) => `## Section ${i + 1}\n\nParagraph ${i + 1} has some words, and **bold${i + 1}** ones, and goes on until it is long enough to be more than one line in a narrow panel.\n\n- item ${i + 1}a\n- item ${i + 1}b\n`).join('\n');

const mode = (view, name) => view.page.click(`.md-mode-btn[data-mode="${name}"]`);
const shown = { preview: '.md-view:not([hidden]) .md-article', wysiwyg: '.md-wysiwyg:not([hidden]) .ProseMirror', text: '.md-text:not([hidden]) .cm-content' };
const waitMode = async (view, name) => {
  await view.page.waitForSelector(shown[name], { timeout: 30000 });
  await view.page.waitForFunction((m) => document.querySelector('.md-app').dataset.mode === m, { timeout: 30000, polling: 50 }, name);
};
const to = async (view, name) => {
  await mode(view, name);
  await waitMode(view, name);
  await view.settle();
};
const text = (view) => view.eval(() => window.__fsTestHooks.mdt.view.state.doc.toString());
const status = (view) => view.eval(() => document.querySelector('.md-status').textContent);
/** Waits until the file has this text (or passes the check). */
const waitFile = async (host, want, message) => {
  const ok = () => (typeof want === 'function' ? want(host.text) : host.text === want);
  for (const end = Date.now() + 20000; !ok() && Date.now() < end; ) await sleep(20);
  if (typeof want === 'function') assert.ok(ok(), `${message ?? 'the file'}: ${JSON.stringify(host.text.slice(0, 400))}`);
  else assert.equal(host.text, want, message);
};
/** The caret (or a selection) at a place of the text: `line` from 1. */
const select = (view, line, ch, line2 = line, ch2 = ch) =>
  view.eval((l, c, l2, c2) => {
    const { view } = window.__fsTestHooks.mdt;
    const at = (n, k) => view.state.doc.line(n).from + k;
    view.focus();
    view.dispatch({ selection: { anchor: at(l, c), head: at(l2, c2) }, scrollIntoView: true });
  }, line, ch, line2, ch2);
const key = async (view, combo) => {
  const keys = combo.split('+');
  for (const k of keys.slice(0, -1)) await view.page.keyboard.down(k);
  await view.page.keyboard.press(keys.at(-1));
  for (const k of keys.slice(0, -1).reverse()) await view.page.keyboard.up(k);
};
/** The host changes the file (another panel, git, the disk). */
const outside = async (view, host, change) => {
  host.text = change(host.text);
  host.version++;
  await view.push(host.update());
};

H.suite('markdown Text edit (0.2.4)', ({ test }) => {
  // ----- 14: a third mode -----
  test('14: Text edit is a radio of the same panel; it shows the whole source with line numbers and the tab stays', async (h) => {
    const host = mdHost('t14.md', DOC);
    return h.use(host, HOOKS, async (view) => {
      assert.deepEqual(await view.eval(() => [...document.querySelectorAll('.md-modes [role=radio]')].map((b) => b.textContent)), ['Preview', 'Edit', 'Text edit']);
      await to(view, 'text');
      assert.equal(await text(view), DOC);
      const seen = await view.eval(() => ({
        checked: document.querySelector('.md-mode-btn[data-mode="text"]').getAttribute('aria-checked'),
        panes: [...document.querySelectorAll('.md-body > :is(.md-view, .md-wysiwyg, .md-text)')].filter((e) => e.offsetParent).length,
        numbers: document.querySelector('.md-text .cm-lineNumbers')?.textContent.includes('12'),
        name: document.querySelector('.cm-content').getAttribute('aria-label'),
        focus: document.activeElement.classList.contains('cm-content'),
      }));
      assert.deepEqual(seen, { checked: 'true', panes: 1, numbers: true, name: 't14.md source', focus: true });
      assert.deepEqual(host.modes, ['text']);
      // Nothing changes by looking.
      await to(view, 'wysiwyg');
      await to(view, 'text');
      await to(view, 'preview');
      assert.equal(host.text, DOC);
      assert.deepEqual(host.edits, []);
    });
  });

  test('14: with the keyboard the focus stays on the radio, and the panel opens in Text edit after a reload', async (h) => {
    const host = mdHost('t14b.md', DOC);
    return h.use(host, HOOKS, async (view) => {
      await view.page.focus('.md-mode-btn[data-mode="preview"]');
      await key(view, 'ArrowRight');
      await waitMode(view, 'wysiwyg');
      await key(view, 'ArrowRight');
      await waitMode(view, 'text');
      assert.equal(await view.eval(() => document.activeElement.dataset.mode), 'text');
      host.mode = 'preview';
      await view.reload();
      await waitMode(view, 'text');
      assert.equal(await text(view), DOC);
      assert.equal(host.mode, 'text');
    });
  });

  test('14: a Preview shows the text typed in Text edit at once, never the old text', async (h) => {
    const host = mdHost('t14c.md', DOC);
    return h.use(host, HOOKS, async (view) => {
      await to(view, 'text');
      await select(view, 5, 7);
      await view.page.keyboard.type(' new');
      await view.eval(() => {
        window.__seen = new Set();
        const look = () => {
          const v = document.querySelector('.md-view');
          if (!v.hidden) window.__seen.add(v.querySelector('h1')?.textContent.trim());
          requestAnimationFrame(look);
        };
        look();
      });
      await to(view, 'preview');
      assert.deepEqual(await view.eval(() => [...window.__seen]), ['Title new']);
    });
  });

  test('14: a Preview that needs a moment says so, and Ctrl+F waits for it', async (h) => {
    const host = mdHost('t14d.md', DOC);
    const receive = host.receive;
    let slow = true;
    host.receive = async (msg) => {
      const answer = await receive(msg);
      for (const end = Date.now() + 30000; slow && msg.type === 'setMode' && msg.mode === 'preview' && Date.now() < end; ) await sleep(20);
      return answer;
    };
    return h.use(host, HOOKS, async (view) => {
      await to(view, 'text');
      await select(view, 5, 7);
      await view.page.keyboard.type(' new'); // (the same text as before is shown at once)
      await mode(view, 'preview');
      await view.page.waitForFunction(() => document.querySelector('.md-status').textContent === 'Loading Preview…', { timeout: 10000, polling: 50 });
      const pane = () => view.eval(() => { const e = document.querySelector('.md-text'); return [e.hidden, e.getAttribute('aria-busy'), getComputedStyle(e).opacity < 1]; });
      await view.settle();
      assert.deepEqual(await pane(), [false, 'true', true]);
      await key(view, 'Control+f');
      assert.equal(await view.eval(() => document.activeElement.matches('input')), false, 'no field of a pane that is not on screen');
      slow = false;
      await waitMode(view, 'preview');
      await view.page.waitForFunction(() => document.activeElement.matches('input') && !document.activeElement.closest('.md-text'), { timeout: 10000, polling: 50 });
      assert.deepEqual([await pane(), await status(view)], [[true, null, false], '']);
    });
  });

  // ----- 15: data safety -----
  test('15: typing sends only the changed characters, and every line end, tab and space stays', async (h) => {
    const source = '# T\r\n\r\nline with two spaces  \r\n\ttab 😀\r\nno end';
    const host = mdHost('t15.md', source);
    return h.use(host, HOOKS, async (view) => {
      await to(view, 'text');
      await select(view, 4, 7);
      await view.page.keyboard.type('x');
      await waitFile(host, source.replace('😀', '😀x'));
      assert.deepEqual(host.edits[0], [{ start: source.indexOf('😀') + 2, end: source.indexOf('😀') + 2, oldText: '', text: 'x' }]);
      await select(view, 5, 6);
      await key(view, 'Enter');
      await view.page.keyboard.type('y');
      await waitFile(host, source.replace('😀', '😀x') + '\r\ny');
      assert.deepEqual(host.refused, []);
    });
  });

  test('15: the first key after a save is in the file at once; the rest follows while the user types on', async (h) => {
    const host = mdHost('t15b.md', DOC);
    return h.use(host, HOOKS, async (view) => {
      await to(view, 'text');
      await select(view, 5, 7);
      const t0 = Date.now();
      await view.page.keyboard.press('a');
      await waitFile(host, (t) => t.includes('# Titlea'));
      assert.ok(host.edits.length === 1);
      void t0;
      for (let i = 0; i < 30; i++) {
        await view.page.keyboard.press('b');
        await sleep(100);
      }
      assert.ok(host.text.includes('# Titleabbbbbbbb'), 'typing without a pause is sent on the way');
      await waitFile(host, (t) => t.includes(`# Titlea${'b'.repeat(30)}`));
    });
  });

  test('15: save, undo and redo go to VS Code behind the typing; one history over the three modes', async (h) => {
    const host = mdHost('t15c.md', DOC);
    return h.use(host, HOOKS, async (view) => {
      await to(view, 'text');
      await select(view, 5, 7);
      await view.page.keyboard.type('123');
      await key(view, 'Control+s');
      await view.settle();
      assert.deepEqual(host.commands, ['save']);
      assert.ok(host.text.includes('# Title123'));
      await to(view, 'wysiwyg');
      await view.page.evaluate(() => {
        const { mw, editor } = window.__fsTestHooks.mdw;
        editor.action((ctx) => {
          const v = ctx.get(mw.core.editorViewCtx);
          v.focus();
          let at = 0;
          v.state.doc.descendants((node, pos) => void (node.type.name === 'heading' && !at && (at = pos)));
          v.dispatch(v.state.tr.insertText('E', at + 1));
        });
      });
      await waitFile(host, (t) => t.includes('# ETitle123'));
      await to(view, 'text');
      assert.ok((await text(view)).includes('# ETitle123'));
      await view.page.focus('.cm-content');
      await key(view, 'Control+z');
      await view.page.waitForFunction(() => window.__fsTestHooks.mdt.view.state.doc.line(5).text === '# Title123', { timeout: 10000, polling: 50 });
      while (host.undoStack.length) {
        await key(view, 'Control+z');
        await view.settle();
      }
      assert.equal(host.text, DOC);
      assert.equal(await text(view), DOC);
      await key(view, 'Control+y');
      await view.settle();
      assert.notEqual(host.text, DOC);
      assert.equal(await text(view), host.text);
      const caret = await view.eval(() => { const s = window.__fsTestHooks.mdt.view.state; return s.doc.lineAt(s.selection.main.head).number; });
      assert.equal(caret, 5, 'the caret is at the change');
    });
  });

  test('15: a switch, a flush request and a closing page send the typing first', async (h) => {
    const host = mdHost('t15d.md', DOC);
    return h.use(host, HOOKS, async (view) => {
      await to(view, 'text');
      await select(view, 5, 7);
      await view.page.keyboard.type('AB');
      await mode(view, 'preview');
      await waitMode(view, 'preview');
      assert.ok(host.text.includes('# TitleAB'));
      await to(view, 'text');
      await select(view, 5, 9);
      await view.page.keyboard.type('CD');
      await view.push({ type: 'flushRequest', id: 7 });
      for (const end = Date.now() + 10000; !host.flushed.length && Date.now() < end; ) await sleep(10);
      assert.deepEqual(host.flushed, [7]);
      assert.ok(host.text.includes('# TitleABCD'));
      await view.page.keyboard.type('EF');
      await view.eval(() => window.dispatchEvent(new Event('pagehide')));
      await waitFile(host, (t) => t.includes('# TitleABCDEF'));
    });
  });

  test('15: a change from outside comes in under the typing; nothing typed is lost, and the view does not move', async (h) => {
    const host = mdHost('t15e.md', LONG);
    return h.use(host, HOOKS, async (view) => {
      await to(view, 'text');
      const line = await view.eval(() => { const { doc } = window.__fsTestHooks.mdt.view.state; for (let i = 1; i <= doc.lines; i++) if (doc.line(i).text === '## Section 40') return i; });
      await select(view, line, 13);
      const top = () => view.eval(() => { const v = window.__fsTestHooks.mdt.view; return Math.round(v.coordsAtPos(v.state.selection.main.head).top); });
      await view.settle();
      const before = await top();
      await view.page.keyboard.type('mine');
      await outside(view, host, (t) => `new line\n\n${t.replace('Paragraph 60 ', 'Paragraph SIXTY ')}`);
      await waitFile(host, (t) => t.startsWith('new line') && t.includes('## Section 40mine') && t.includes('SIXTY'));
      await view.settle();
      assert.equal(await text(view), host.text);
      assert.ok(Math.abs((await top()) - before) <= 1, 'the line of the caret stays where it is');
      // Our own typing sent on an old version is moved, not refused for good.
      assert.equal(await status(view), '');
    });
  });

  // Text above the view comes in: an empty line at the top looks like every other empty line.
  test('15: a change from outside above the view does not move it, whatever line is at the top', async (h) => {
    const host = mdHost('t15g.md', LONG);
    return h.use(host, HOOKS, async (view) => {
      await to(view, 'text');
      const top = () => view.eval(() => { const v = window.__fsTestHooks.mdt.view; const line = v.state.doc.lineAt(v.lineBlockAtHeight(v.scrollDOM.getBoundingClientRect().top + 3 - v.documentTop).from); return [line.text, v.state.doc.lines - line.number]; });
      const empty = [];
      for (let i = 0; i < 7; i++) {
        await view.eval((i) => { const v = window.__fsTestHooks.mdt.view; v.scrollDOM.scrollTop = v.lineBlockAt(v.state.doc.line(101 + i).from).top + 1; }, i);
        await view.settle();
        const before = await top();
        empty.push(before[0] === '');
        await outside(view, host, (t) => `new line\n\n${t}`);
        await waitFile(host, (t) => t.startsWith('new line'));
        await view.settle();
        assert.equal(await text(view), host.text);
        assert.deepEqual(await top(), before);
      }
      assert.ok(empty.includes(true), 'an empty line was at the top');
    });
  });

  test('15: a refused change stays in the text with the reason; the next key tries again; leaving asks once', async (h) => {
    const host = mdHost('t15f.md', DOC);
    const receive = host.receive;
    let refuse = true;
    host.receive = async (msg) => (refuse && msg.type === 'edit' ? [{ type: 'editResult', editId: msg.editId, accepted: false, code: 'failed', reason: 'The disk said no.', version: host.version }] : receive(msg));
    return h.use(host, HOOKS, async (view) => {
      await to(view, 'text');
      await select(view, 5, 7);
      await view.page.keyboard.type('X');
      await view.page.waitForFunction(() => document.querySelector('.md-status').textContent.includes('The disk said no.'), { timeout: 10000, polling: 50 });
      assert.ok((await text(view)).includes('# TitleX'));
      await mode(view, 'preview');
      await view.page.waitForFunction(() => /choose Preview again/.test(document.querySelector('.md-status').textContent), { timeout: 10000, polling: 50 });
      assert.equal(await view.eval(() => document.querySelector('.md-app').dataset.mode), 'text');
      // The host must know that this typing is still only here: it keeps the tab open.
      await view.push({ type: 'flushRequest', id: 3 });
      for (const end = Date.now() + 10000; !host.flushed.length && Date.now() < end; ) await sleep(10);
      assert.deepEqual(host.flushed, ['3 not ok']);
      refuse = false;
      await view.page.focus('.cm-content');
      await view.page.keyboard.type('Y');
      await waitFile(host, (t) => t.includes('# TitleXY'));
      await view.settle();
      refuse = true;
      await view.page.keyboard.type('Z');
      await mode(view, 'preview');
      await view.page.waitForFunction(() => /choose Preview again/.test(document.querySelector('.md-status').textContent), { timeout: 10000, polling: 50 });
      await mode(view, 'preview');
      await waitMode(view, 'preview');
      assert.ok(host.text.includes('# TitleXY') && !host.text.includes('XYZ'));
      assert.equal(await view.eval(() => document.querySelector('.md-article h1').textContent.trim()), 'TitleXY');
    });
  });

  test('15: a host that answers late (a slow save): the edit is not sent twice, and what was typed meanwhile follows', async (h) => {
    const host = mdHost('t15h.md', DOC);
    const receive = host.receive;
    let slow = true;
    host.receive = async (msg) => {
      if (msg.type === 'edit' && slow) {
        while (slow) await sleep(20);
      }
      return receive(msg);
    };
    const before = (page) =>
      page.evaluateOnNewDocument(() => {
        window.__fsTestHooks = {};
        const { setTimeout } = window;
        window.setTimeout = (fn, ms, ...args) => setTimeout(fn, ms === 15_000 ? 300 : ms, ...args); // MDT_ANSWER_MS
      });
    return h.use(host, { before, ignoreErrors: /was not answered by the host/ }, async (view) => {
      await to(view, 'text');
      await select(view, 5, 7);
      await view.page.keyboard.type('one');
      await view.page.waitForFunction(() => /does not answer/.test(document.querySelector('.md-status').textContent), { timeout: 10000, polling: 50 });
      await view.page.keyboard.type('two');
      // A switch does not wait for ever: it says that the change is not in the file.
      await mode(view, 'preview');
      await view.page.waitForFunction(() => /choose Preview again/.test(document.querySelector('.md-status').textContent), { timeout: 10000, polling: 50 });
      slow = false;
      await waitFile(host, DOC.replace('# Title', '# Titleonetwo'));
      await view.page.waitForFunction(() => document.querySelector('.md-status').textContent === '', { timeout: 20000, polling: 50 });
      assert.equal(await text(view), host.text);
      assert.equal(await status(view), '');
    });
  });

  test('15: a character the encoding of the file cannot hold is marked and waits alone; what is typed before and after it is in the file', async (h) => {
    const host = mdHost('t15i.md', 'start\n\nend\n');
    const receive = host.receive;
    let utf8 = false;
    host.receive = async (msg) => {
      const lost = msg.type === 'edit' && !utf8 ? [...new Set(msg.intent.edits.flatMap((e) => [...e.text]).filter((c) => c > '\u00ff'))] : [];
      if (!lost.length) return receive(msg);
      host.refused.push(lost.join(''));
      return [{ type: 'editResult', editId: msg.editId, accepted: false, code: 'blocked', reason: `Not in the file: ${lost.join('')}`, version: host.version, lost }];
    };
    const marked = (view) => view.eval(() => [...document.querySelectorAll('.mdt-lost')].map((e) => e.textContent).join(''));
    return h.use(host, HOOKS, async (view) => {
      await to(view, 'text');
      await select(view, 1, 5);
      await view.page.keyboard.type(' é → é 😀!');
      await waitFile(host, 'start é  é !\n\nend\n');
      await select(view, 3, 0);
      await view.page.keyboard.type('more ');
      await waitFile(host, 'start é  é !\n\nmore end\n');
      assert.equal(await text(view), 'start é → é 😀!\n\nmore end\n');
      assert.equal(await marked(view), '→😀');
      assert.match(await status(view), /Not in the file: →😀/);
      // Nothing is sent over and over while nobody types.
      await view.push({ type: 'flushRequest', id: 1 });
      for (const end = Date.now() + 10000; !host.flushed.length && Date.now() < end; ) await sleep(10);
      assert.deepEqual(host.flushed, ['1 not ok']);
      const asked = host.refused.length;
      await sleep(300);
      assert.equal(host.refused.length, asked);
      // Undo is not stopped by it, and a change from outside comes in around it.
      await key(view, 'Control+z');
      await waitFile(host, 'start é  é !\n\nend\n');
      await outside(view, host, (t) => `new\n${t}`);
      await view.page.waitForFunction(() => window.__fsTestHooks.mdt.view.state.doc.toString() === 'new\nstart é → é 😀!\n\nend\n', { timeout: 10000, polling: 50 });
      assert.equal(await marked(view), '→😀');
      // One is taken out, for the other one the file gets an encoding that has it.
      await select(view, 2, 8, 2, 9);
      await key(view, 'Delete');
      await view.page.waitForFunction(() => /^Not in the file: 😀$/.test(document.querySelector('.md-status').textContent), { timeout: 10000, polling: 50 });
      utf8 = true;
      await view.push({ type: 'flushRequest', id: 2 });
      await waitFile(host, 'new\nstart é  é 😀!\n\nend\n');
      await view.page.waitForFunction(() => !document.querySelector('.mdt-lost') && document.querySelector('.md-status').textContent === '', { timeout: 10000, polling: 50 });
      assert.equal(await text(view), host.text);
    });
  });

  test('15: a character the encoding cannot hold, typed and taken out again: the message goes', async (h) => {
    const host = mdHost('t15j.md', 'start\n');
    const receive = host.receive;
    host.receive = async (msg) => (msg.type === 'edit' && msg.intent.edits.some((e) => e.text.includes('→')) ? [{ type: 'editResult', editId: msg.editId, accepted: false, code: 'blocked', reason: 'Not in the file: →', version: host.version, lost: ['→'] }] : receive(msg));
    return h.use(host, HOOKS, async (view) => {
      await to(view, 'text');
      await select(view, 1, 5);
      await view.page.keyboard.type('→');
      await view.page.waitForFunction(() => document.querySelector('.md-status').textContent && document.querySelector('.mdt-lost'), { timeout: 10000, polling: 50 });
      await key(view, 'Backspace');
      await view.page.waitForFunction(() => document.querySelector('.md-status').textContent === '', { timeout: 10000, polling: 50 });
      assert.deepEqual([host.text, host.edits], ['start\n', []]);
    });
  });

  test('15: read-only and the save check: the source is shown and cannot be typed in; "Edit anyway" is offered', async (h) => {
    const host = mdHost('t15g.md', DOC, { editState: { editable: false, code: 'readOnly', reason: 'This file is read-only.', kinds: [] } });
    return h.use(host, HOOKS, async (view) => {
      await to(view, 'text');
      await select(view, 5, 7);
      await view.page.keyboard.type('X');
      await key(view, 'Tab');
      assert.equal(await text(view), DOC);
      assert.equal(await status(view), 'This file is read-only.');
      assert.equal(await view.eval(() => document.querySelector('.cm-content').getAttribute('aria-readonly')), 'true');
      const state = { editable: true, kinds: ['toggleTask'], code: 'fidelity', reason: 'Mixed line ends.', canEditAnyway: { title: 'Saving would change line ends', details: ['a'] } };
      host.editState = state;
      await view.push({ type: 'editState', state });
      await view.page.waitForSelector('.md-anyway:not([hidden])', { timeout: 5000 });
      host.editState = { editable: true, kinds: ['mdText'] };
      await view.push({ type: 'editState', state: host.editState });
      await view.settle();
      await view.page.focus('.cm-content');
      await view.page.keyboard.type('X');
      await waitFile(host, (t) => t !== DOC && t.length === DOC.length + 1);
    });
  });

  test('15: fuzz: typing, deletes, pastes and changes from outside over all line ends give the file the text on the screen, byte for byte', async (h) => {
    let seed = 20271;
    const rnd = (n) => ((seed = (seed * 1103515245 + 12345) & 0x7fffffff) >> 8) % n;
    const pieces = ['# H', '', 'text  ', '\tcode', '- a', '  - b\t', '😀 é 漢字', '| a | b |', '|---|---|', '&amp; \\* <b>', '```', '> q', '   ', 'a'.repeat(300), '\u00a0x\u200b'];
    for (let round = 0; round < 12; round++) {
      const eol = round % 2 ? '\r\n' : '\n';
      const lines = Array.from({ length: 5 + rnd(40) }, () => pieces[rnd(pieces.length)]);
      const source = lines.join(eol) + (rnd(2) ? eol : '');
      const host = mdHost(`fuzz${round}.md`, source, { eol });
      const receive = host.receive;
      host.receive = async (msg) => {
        await sleep(rnd(30)); // answers come late, so changes cross
        return receive(msg);
      };
      await h.use(host, HOOKS, async (view) => {
        await to(view, 'text');
        assert.equal((await text(view)).split('\n').join(eol), source);
        const marks = [];
        let other = 0;
        for (let step = 0; step < 40; step++) {
          const kind = rnd(10);
          if (kind < 6) {
            const mark = `«${round}.${step}»`;
            marks.push(mark);
            await view.eval((mark, at, nl) => {
              const { view } = window.__fsTestHooks.mdt;
              let pos = Math.floor((at / 1000) * view.state.doc.length);
              // not inside a mark, an emoji or an outside line
              const { text, from } = view.state.doc.lineAt(pos);
              pos = from + (/<out/.test(text) || /«[^»]*$/.test(text.slice(0, pos - from)) || /[\ud800-\udbff]$/.test(text.slice(0, pos - from)) ? text.length : pos - from);
              view.dispatch({ changes: { from: pos, insert: nl ? `${mark}\n` : mark }, userEvent: 'input.type' });
            }, mark, rnd(1000), rnd(3) === 0);
          } else if (kind < 8) {
            // Deletes a line that has no mark.
            await view.eval((at) => {
              const { view } = window.__fsTestHooks.mdt;
              const line = view.state.doc.line(1 + Math.floor((at / 1000) * view.state.doc.lines));
              if (!/[«»]|<out/.test(line.text)) view.dispatch({ changes: { from: line.from, to: line.to }, userEvent: 'delete' });
            }, rnd(1000));
          } else if (kind === 8) {
            const add = `<out${other++}>${eol}`;
            await outside(view, host, (t) => (rnd(2) ? add + t : t.endsWith(eol) ? t + add : t + eol + add));
          } else await sleep(rnd(200));
          if (rnd(4) === 0) await sleep(rnd(60));
        }
        await view.push({ type: 'flushRequest', id: 1 });
        for (const end = Date.now() + 20000; !host.flushed.length && Date.now() < end; ) await sleep(10);
        await view.settle();
        assert.equal((await text(view)).split('\n').join(eol), host.text, `round ${round}: the file is what the screen shows`);
        for (const mark of marks) assert.equal(host.text.split(mark).length, 2, `round ${round}: ${mark} is once in the file`);
        for (let i = 0; i < other; i++) assert.ok(host.text.includes(`<out${i}>`), `round ${round}: <out${i}>`);
        if (eol === '\n') assert.ok(!host.text.includes('\r'));
        else assert.ok(!/(^|[^\r])\n/.test(host.text), 'every line end is CRLF');
      });
    }
  }, { timeout: 240000 });

  // ----- 16: the same place -----
  test('16: the line at the top and the caret stay over the three modes, both ways', async (h) => {
    const host = mdHost('t16.md', LONG);
    return h.use(host, { ...HOOKS, width: 1000, height: 700 }, async (view) => {
      await view.eval(() => (document.querySelector('.md-view').scrollTop = 4000));
      await view.settle();
      const topText = (name) => view.eval((name) => {
        const pane = document.querySelector({ preview: '.md-view', wysiwyg: '.md-wysiwyg', text: '.md-text' }[name]);
        const box = pane.getBoundingClientRect();
        const rows = [...pane.querySelectorAll(name === 'text' ? '.cm-line' : '.md-page :is(h2, p, li)')];
        const row = rows.find((e) => e.getBoundingClientRect().bottom > box.top + 6 && /\d/.test(e.textContent));
        return Number(/\d+/.exec(row.textContent)[0]);
      }, name);
      const start = await topText('preview');
      assert.ok(start > 10);
      for (const name of ['text', 'wysiwyg', 'text', 'preview', 'wysiwyg', 'preview', 'text', 'preview']) {
        await to(view, name);
        assert.ok(Math.abs((await topText(name)) - start) <= 1, `${name}: section ${await topText(name)}, was ${start}`);
      }
      // The caret: the same word in Edit, and back.
      await to(view, 'text');
      const word = `bold${start + 1}`;
      await view.eval((word) => {
        const { view } = window.__fsTestHooks.mdt;
        view.dispatch({ selection: { anchor: view.state.doc.toString().indexOf(`**${word}`) + 4 } });
      }, word);
      const caret = await view.eval(() => window.__fsTestHooks.mdt.view.state.selection.main.head);
      await to(view, 'wysiwyg');
      const inEdit = await view.eval(() => {
        const { mw, editor } = window.__fsTestHooks.mdw;
        return editor.action((ctx) => { const { $head } = ctx.get(mw.core.editorViewCtx).state.selection; return $head.parent.textContent.slice(Math.max(0, $head.parentOffset - 2), $head.parentOffset + 3); });
      });
      assert.equal(inEdit, word.slice(0, 5));
      await to(view, 'text');
      assert.equal(await view.eval(() => window.__fsTestHooks.mdt.view.state.selection.main.head), caret);
      await to(view, 'preview');
      await to(view, 'text');
      assert.equal(await view.eval(() => window.__fsTestHooks.mdt.view.state.selection.main.head), caret, 'also over the Preview');
    });
  });

  // ----- 17: a good text editor for Markdown -----
  test('17: the parts of Markdown have classes with theme colours; front matter is no heading; long lines wrap', async (h) => {
    const host = mdHost('t17.md', `${DOC}\n${'long words '.repeat(80)}\n`);
    return h.use(host, { ...HOOKS, theme: 'dark', width: 700 }, async (view) => {
      await to(view, 'text');
      const look = await view.eval(() => {
        const line = (n) => [...document.querySelectorAll('.cm-line')][n - 1];
        const colour = (el) => getComputedStyle(el).color;
        const s = document.querySelector('.md-text .cm-scroller');
        return {
          front: !line(2).querySelector('.mdt-h') && !!line(2).querySelector('.mdt-meta'),
          heading: !!line(5).querySelector('.mdt-h1'),
          bold: getComputedStyle([...line(7).querySelectorAll('.mdt-strong')].find((e) => e.textContent === 'bold')).fontWeight,
          differs: colour(line(5).querySelector('.mdt-h1')) !== colour(line(7)),
          code: !!line(19).querySelector('.mdt-code'),
          noScroll: s.scrollWidth <= s.clientWidth,
          active: document.querySelectorAll('.cm-activeLine').length,
        };
      });
      assert.deepEqual(look, { front: true, heading: true, bold: '700', differs: true, code: true, noScroll: true, active: 1 });
    });
  });

  test('17: Enter goes on with a list, Tab and Shift+Tab move an item with what is below it, Esc then Tab leaves the text', async (h) => {
    const host = mdHost('t17b.md', '- one\n- two\n  - deep\n- three\n\n1. a\n2. b\n');
    return h.use(host, HOOKS, async (view) => {
      await to(view, 'text');
      await select(view, 2, 5);
      await key(view, 'Tab');
      assert.equal(await text(view), '- one\n  - two\n    - deep\n- three\n\n1. a\n2. b\n');
      await key(view, 'Shift+Tab');
      assert.equal(await text(view), '- one\n- two\n  - deep\n- three\n\n1. a\n2. b\n');
      await select(view, 1, 2);
      await key(view, 'Tab');
      assert.equal(await text(view), '- one\n- two\n  - deep\n- three\n\n1. a\n2. b\n', 'the first item has nothing to go under');
      await select(view, 7, 4);
      await key(view, 'Tab');
      assert.match(await text(view), /1\. a\n {3}2\. b\n/);
      await key(view, 'Shift+Tab');
      await select(view, 4, 7);
      await key(view, 'Enter');
      await view.page.keyboard.type('four');
      assert.match(await text(view), /- three\n- four\n/);
      await key(view, 'Enter');
      await key(view, 'Enter');
      assert.match(await text(view), /- four\n\n/, 'Enter in an empty item ends the list');
      await key(view, 'Escape');
      await key(view, 'Tab');
      assert.equal(await view.eval(() => !!document.activeElement.closest('.cm-content')), false);
    });
  });

  test('17: after Escape, Tab leaves the text however long the user waits; any other key ends that', async (h) => {
    const host = mdHost('t17d.md', 'x\ny\n');
    return h.use(host, HOOKS, async (view) => {
      await to(view, 'text');
      const inText = () => view.eval(() => !!document.activeElement.closest('.cm-content'));
      await select(view, 1, 1);
      await key(view, 'Escape');
      await view.eval(() => { const now = Date.now; Date.now = () => now() + 60_000; }); // a minute later
      await key(view, 'Tab');
      assert.deepEqual([await inText(), await text(view)], [false, 'x\ny\n']);
      await select(view, 1, 1);
      await key(view, 'Tab');
      assert.deepEqual([await inText(), await text(view)], [true, 'x   \ny\n'], 'back in the text, Tab indents again');
      await key(view, 'Escape');
      await view.page.keyboard.type('z');
      await key(view, 'Tab');
      assert.deepEqual([await inText(), await text(view)], [true, 'x   z   \ny\n']);
    });
  });

  test('17: Tab in front matter and in a code block indents like in every text editor, list marks or not', async (h) => {
    const host = mdHost('t17e.md', '---\ntags:\n- a\n---\n\n```diff\n- old\n+ new\n```\n\n```yaml\nk:\n- b\n```\n\n- first\n- second\n');
    return h.use(host, HOOKS, async (view) => {
      await to(view, 'text');
      const line = async (n) => (await text(view)).split('\n')[n - 1];
      await select(view, 3, 0);
      await key(view, 'Tab');
      assert.equal(await line(3), '    - a');
      await key(view, 'Shift+Tab');
      assert.equal(await line(3), '- a');
      await select(view, 7, 0, 8, 5);
      await key(view, 'Tab');
      assert.deepEqual([await line(7), await line(8)], ['    - old', '    + new']);
      await select(view, 13, 0);
      await key(view, 'Tab');
      assert.equal(await line(13), '    - b');
      // The first item of a real list cannot go in: that is said.
      await select(view, 16, 2);
      await key(view, 'Tab');
      assert.equal(await line(16), '- first');
      assert.match(await status(view), /first item/);
      await select(view, 17, 2);
      await key(view, 'Tab');
      assert.equal(await line(17), '  - second');
    });
  });

  test('17: Alt+Left and Alt+Right stay keys of VS Code (Go Back, Go Forward)', async (h) => {
    const host = mdHost('t17f.md', 'one two **three four**\n');
    return h.use(host, HOOKS, async (view) => {
      await to(view, 'text');
      await view.eval(() => { window.__keys = []; window.addEventListener('keydown', (e) => { if (!e.key.startsWith('Arrow')) return; window.__keys.push([e.key, e.defaultPrevented]); e.preventDefault(); }); });
      await select(view, 1, 10);
      await key(view, 'Alt+ArrowLeft');
      await key(view, 'Alt+ArrowRight');
      assert.deepEqual(await view.eval(() => window.__keys), [['ArrowLeft', false], ['ArrowRight', false]]);
      assert.equal(await view.eval(() => window.__fsTestHooks.mdt.view.state.selection.main.head), 10);
    });
  });

  test('17: Ctrl+B, Ctrl+I and Ctrl+K set and take away the marks, also at several carets, and do not reach VS Code', async (h) => {
    const host = mdHost('t17c.md', 'alpha beta\ngamma delta\nhttps://a.b/c\n');
    return h.use(host, HOOKS, async (view) => {
      await view.eval(() => { window.__leaked = []; window.addEventListener('keydown', (e) => e.ctrlKey && e.key.length === 1 && window.__leaked.push(e.key)); });
      await to(view, 'text');
      await select(view, 1, 0, 1, 5);
      await key(view, 'Control+b');
      assert.match(await text(view), /^\*\*alpha\*\* beta/);
      await key(view, 'Control+i');
      assert.match(await text(view), /^\*\*\*alpha\*\*\* beta/);
      await key(view, 'Control+b');
      assert.match(await text(view), /^\*alpha\* beta/);
      await key(view, 'Control+i');
      assert.match(await text(view), /^alpha beta/);
      await select(view, 1, 8);
      await key(view, 'Control+b');
      assert.match(await text(view), /^alpha \*\*beta\*\*/, 'the word at the caret');
      await key(view, 'Control+b');
      await view.eval(() => {
        const { view, cm } = window.__fsTestHooks.mdt;
        view.dispatch({ selection: cm.EditorSelection.create([cm.EditorSelection.range(0, 5), cm.EditorSelection.range(11, 16)]) });
      });
      await key(view, 'Control+i');
      assert.match(await text(view), /^\*alpha\* beta\n\*gamma\* delta/);
      await select(view, 2, 8, 2, 13);
      await key(view, 'Control+k');
      await view.page.keyboard.type('u');
      assert.match(await text(view), /\*gamma\* \[delta\]\(u\)\n/);
      await select(view, 3, 0, 3, 13);
      await key(view, 'Control+k');
      await view.page.keyboard.type('n');
      assert.match(await text(view), /\[n\]\(https:\/\/a\.b\/c\)/);
      assert.deepEqual(await view.eval(() => window.__leaked), []);
      const now = await text(view);
      await waitFile(host, now);
    });
  });

  // ----- 18: find and replace -----
  test('18: Ctrl+F finds with a count, case and whole word; Ctrl+H replaces one or all in one undo step; Escape closes', async (h) => {
    const host = mdHost('t18.md', 'Cat cat catalog\n\ncat\n');
    return h.use(host, HOOKS, async (view) => {
      await to(view, 'text');
      const count = () => view.eval(() => document.querySelector('.mdt-find .fv-find-count').textContent);
      const counted = (want) => view.page.waitForFunction((want) => document.querySelector('.mdt-find .fv-find-count')?.textContent === want, { timeout: 5000, polling: 30 }, want);
      await key(view, 'Control+f');
      assert.equal(await view.eval(() => document.activeElement.getAttribute('aria-label')), 'Find in the text');
      await view.page.keyboard.type('cat');
      await counted('1 of 4');
      await key(view, 'Enter');
      await counted('2 of 4');
      await key(view, 'Shift+Enter');
      await counted('1 of 4');
      await key(view, 'F3');
      await counted('2 of 4');
      await key(view, 'Alt+c');
      await counted('1 of 3');
      await key(view, 'Alt+w');
      await counted('1 of 2');
      assert.equal(await view.eval(() => document.querySelectorAll('.cm-searchMatch').length), 2);
      await key(view, 'Control+h');
      assert.equal(await view.eval(() => document.activeElement.getAttribute('aria-label')), 'Replace with');
      await view.page.keyboard.type('dog');
      await key(view, 'Enter');
      await waitFile(host, 'Cat dog catalog\n\ncat\n');
      await key(view, 'Alt+w');
      await key(view, 'Control+Alt+Enter');
      await waitFile(host, 'Cat dog dogalog\n\ndog\n');
      assert.equal(host.edits.length, 2, 'Replace all is one edit');
      assert.equal(await count(), 'No results');
      await key(view, 'Escape');
      assert.deepEqual(await view.eval(() => [!!document.querySelector('.mdt-find')?.offsetParent, document.activeElement.classList.contains('cm-content')]), [false, true]);
      // The selected text is what is looked for.
      await select(view, 1, 4, 1, 7);
      await key(view, 'Control+f');
      assert.equal(await view.eval(() => document.activeElement.value), 'dog');
      await counted('1 of 3');
      // The button of the bar closes it too.
      await view.page.click('.md-find-btn');
      assert.equal(await view.eval(() => !!document.querySelector('.mdt-find')?.offsetParent), false);
    });
  });

  test('18: after Replace all the focus stays in the bar and Escape closes it; the message has the right count', async (h) => {
    const host = mdHost('t18b.md', 'a b\n'.repeat(20_001));
    return h.use(host, HOOKS, async (view) => {
      await to(view, 'text');
      await key(view, 'Control+h');
      await view.page.focus('[aria-label="Find in the text"]');
      await view.page.keyboard.type('b');
      await view.page.waitForFunction(() => document.querySelector('.mdt-find .fv-find-count').textContent === '1 of 20000+', { timeout: 20000, polling: 50 });
      await view.eval(() => [...document.querySelectorAll('.mdt-find button')].find((b) => b.textContent === 'Replace all').focus());
      await key(view, 'Enter');
      await waitFile(host, 'a \n'.repeat(20_001));
      assert.equal(await view.eval(() => document.activeElement.getAttribute('aria-label')), 'Replace with');
      assert.match(await status(view), /^Replaced every match/);
      await view.eval(() => document.activeElement.blur());
      await key(view, 'Escape');
      assert.deepEqual(await view.eval(() => [!!document.querySelector('.mdt-find')?.offsetParent, document.activeElement.classList.contains('cm-content')]), [false, true]);
    });
  });

  test('18: the find bar never covers the match, and opening it does not move the text', async (h) => {
    const host = mdHost('t18c.md', `needle one is a line that goes on\nneedle two\n\n${LONG}`);
    for (const width of [420, 1000]) {
      await h.use(host, { ...HOOKS, width }, async (view) => {
        await to(view, 'text');
        const top = () => view.eval(() => { const v = window.__fsTestHooks.mdt.view; return Math.round(v.coordsAtPos(v.state.doc.line(v.state.doc.lineAt(v.lineBlockAtHeight(v.scrollDOM.getBoundingClientRect().top + 200 - v.documentTop).from).number).from).top); });
        const before = await top();
        await key(view, 'Control+h');
        await view.settle();
        assert.equal(await top(), before, 'the text stays where it is');
        await view.page.focus('[aria-label="Find in the text"]');
        await view.page.keyboard.type('needle');
        for (const count of ['1 of 2', '2 of 2']) {
          await view.page.waitForFunction((c) => document.querySelector('.mdt-find .fv-find-count').textContent === c, { timeout: 5000, polling: 30 }, count);
          await view.settle();
          assert.equal(await view.eval(() => { const r = document.querySelector('.cm-searchMatch-selected').getBoundingClientRect(); return !!document.elementFromPoint(r.left + r.width / 2, r.top + r.height / 2).closest('.cm-searchMatch-selected'); }), true, `${width} px, ${count}`);
          await key(view, 'Enter');
        }
        await key(view, 'Escape');
        await view.settle();
        assert.equal(await view.eval(() => parseFloat(getComputedStyle(document.querySelector('.cm-content')).paddingTop)), 20);
      });
    }
  });

  test('18: in a narrow panel Previous, Next and Close stay together', async (h) => {
    const host = mdHost('t18d.md', DOC);
    for (const width of [300, 220]) {
      await h.use(host, { ...HOOKS, width }, async (view) => {
        await to(view, 'text');
        await key(view, 'Control+f');
        const tops = await view.eval(() => ['Previous match', 'Next match', 'Close'].map((n) => Math.round(document.querySelector(`.mdt-find [aria-label="${n}"]`).getBoundingClientRect().top)));
        assert.equal(new Set(tops).size, 1, `${width} px: ${tops}`);
      });
    }
  });

  test('18: the current match can be read on every part of Markdown', async (h) => {
    for (const theme of ['dark', 'light']) {
      const host = mdHost('t18e.md', '# word head\n\nplain word `word` [word](http://word) **word**\n\n> word\n\n```\nword\n```\n');
      await h.use(host, { ...HOOKS, theme }, async (view) => {
        await to(view, 'text');
        await key(view, 'Control+f');
        await view.page.keyboard.type('word');
        for (let i = 1; i <= 8; i++) {
          await view.page.waitForFunction((c) => document.querySelector('.mdt-find .fv-find-count').textContent === c, { timeout: 5000, polling: 30 }, `${i} of 8`);
          const ratio = await view.eval(() => {
            const px = (c) => { const x = document.createElement('canvas').getContext('2d'); for (const one of c) { x.fillStyle = one; x.fillRect(0, 0, 1, 1); } return [...x.getImageData(0, 0, 1, 1).data].slice(0, 3); };
            const lum = (rgb) => { const [r, g, b] = rgb.map((v) => ((v /= 255) <= 0.03928 ? v / 12.92 : ((v + 0.055) / 1.055) ** 2.4)); return 0.2126 * r + 0.7152 * g + 0.0722 * b; };
            const mark = document.querySelector('.cm-searchMatch-selected');
            let inner = mark;
            while (inner.firstElementChild) inner = inner.firstElementChild;
            const [a, b] = [lum(px([getComputedStyle(inner).color])), lum(px([getComputedStyle(document.body).backgroundColor, getComputedStyle(mark).backgroundColor]))].sort((x, y) => y - x);
            return (a + 0.05) / (b + 0.05);
          });
          assert.ok(ratio >= 4.5, `${theme}, match ${i}: ${ratio.toFixed(2)}`);
          await key(view, 'Enter');
        }
      });
    }
  });

  // ----- 19: contents, zoom, full width -----
  test('19: the contents go to a heading and mark it, zoom and Full width keep the line at the top', async (h) => {
    const host = mdHost('t19.md', LONG);
    return h.use(host, { ...HOOKS, width: 1600 }, async (view) => {
      await to(view, 'text');
      await view.page.click('.md-toc-btn');
      await view.page.click('.md-toc-row[data-key^="section-30@"]');
      await view.settle();
      const topLine = () => view.eval(() => {
        const { view } = window.__fsTestHooks.mdt;
        const box = view.scrollDOM.getBoundingClientRect();
        return view.state.doc.lineAt(view.lineBlockAtHeight(box.top + 12 - view.documentTop).from).text;
      });
      assert.equal(await topLine(), '## Section 30');
      await view.page.waitForFunction(() => document.querySelector('.md-toc-row[aria-current="location"]')?.textContent === 'Section 30', { timeout: 5000 });
      const size = () => view.eval(() => parseFloat(getComputedStyle(document.querySelector('.cm-content')).fontSize));
      const width = () => view.eval(() => document.querySelector('.cm-content').getBoundingClientRect().width);
      const [size0, width0] = [await size(), await width()];
      await view.page.focus('.cm-content');
      await key(view, 'Control+=');
      await key(view, 'Control+=');
      await view.settle();
      assert.ok((await size()) > size0 * 1.2);
      assert.equal(await topLine(), '## Section 30');
      await view.page.click('.md-width-btn');
      await view.settle();
      assert.ok((await width()) > width0 + 100);
      assert.equal(await topLine(), '## Section 30');
      await view.page.focus('.cm-content');
      await key(view, 'Control+0');
      assert.equal(await size(), size0);
    });
  });

  // ----- 20: VS Code's own text editor -----
  test('20: More has "Open in VS Code text editor"; with the kill switch or a very large file the Text edit button does it', async (h) => {
    const host = mdHost('t20.md', LONG);
    await h.use(host, HOOKS, async (view) => {
      await to(view, 'text');
      await view.page.click('.md-toc-btn');
      await view.page.click('.md-toc-row[data-key^="section-5@"]');
      await view.settle();
      await view.page.click('.md-toolbar .fv-more');
      const items = await view.eval(() => [...document.querySelectorAll('.fv-menu [role^=menuitem]')].map((i) => i.textContent));
      assert.ok(items.includes('Open in VS Code text editor'), items.join());
      await view.page.evaluate(() => [...document.querySelectorAll('.fv-menu [role^=menuitem]')].find((i) => i.textContent === 'Open in VS Code text editor').click());
      await view.settle();
      const last = (await view.posted('setMode')).at(-1);
      assert.equal(last.mode, 'vscode');
      assert.ok(Math.abs(last.line - LONG.split('\n').indexOf('## Section 5')) <= 1, String(last.line));
    });
    for (const opts of [{ limits: { wysiwyg: false, reason: 'big', text: false } }, { editState: { editable: false, code: 'disabled', reason: 'Editing is switched off.', kinds: [] } }]) {
      const off = mdHost('t20b.md', DOC, opts);
      await h.use(off, HOOKS, async (view) => {
        await view.page.focus('.md-mode-btn[data-mode="preview"]');
        await key(view, 'End'); // only to the button
        assert.deepEqual(off.modes, []);
        await key(view, 'Enter');
        await view.settle();
        assert.deepEqual(off.modes, ['text']);
        assert.equal(await view.eval(() => document.querySelector('.md-app').dataset.mode), 'preview');
        assert.equal(await view.eval(() => document.querySelector('.cm-editor')), null);
      });
    }
  });

  test('20: the editor file does not load: the page is loaded again in Text edit, and VS Code\'s cut-off files are dropped', async (h) => {
    const host = mdHost('t20c.md', DOC);
    return h.use(host, HOOKS, async (view) => {
      const broken = [];
      await view.page.setRequestInterception(true);
      view.page.on('request', (req) => {
        if (!broken.length && /\/chunks\/md-text-editor-[^/]+\.js$/.test(req.url())) {
          broken.push(req.url());
          void req.respond({ status: 200, contentType: 'text/javascript', body: '' });
        } else void req.continue();
      });
      await view.eval(async () => void (await (await caches.open('vscode-resource-cache-1')).put('/x', new Response('cut'))));
      await mode(view, 'text');
      await view.page.waitForFunction(() => window.__posted.some((m) => m.type === 'reloadPage'), { timeout: 20000, polling: 50 });
      assert.equal((await view.posted('reloadPage'))[0].mode, 'text');
      await view.reload();
      await waitMode(view, 'text');
      assert.equal(await text(view), DOC);
      assert.deepEqual(await view.eval(() => caches.keys()), []);
    });
  });
});
