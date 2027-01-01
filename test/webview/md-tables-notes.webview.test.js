// Edit mode (0.2.5): a table with extra spaces is edited as a table and a note such as `> [!TIP]` as blocks; every line that the user
// does not change keeps its exact text. Many tables and notes: each one is opened, changed in one place, and all other lines are compared.
// FS_MD_CORPUS=<folder>: also every .md file below it.
'use strict';
const assert = require('node:assert/strict');
const fs = require('node:fs');
const path = require('node:path');
const H = require('./harness');
const { mdHost } = require('./md-host');

const M = H.renderer('markdown');
const hooks = { before: async (pg) => pg.evaluateOnNewDocument(() => { window.__fsTestHooks = {}; }), ignoreErrors: /HTTP 404|net::/ };

async function open(h, text, fn, opts = {}) {
  const host = mdHost('keep.md', text);
  await h.use(host, { ...hooks, ...opts }, async (v) => {
    await v.page.click('.md-mode-btn[data-mode="wysiwyg"]');
    await v.page.waitForFunction(() => window.__fsTestHooks.mdw?.state.ready, { timeout: 60000, polling: 30 }).catch((e) => { throw new Error(`${e.message} ${JSON.stringify(host.log).slice(0, 1500)}`); });
    await v.settle();
    assert.deepEqual(await v.posted('edit'), [], 'no edit after the load');
    await fn(v, host);
  });
}
const until = async (v, fn, what) => {
  for (let i = 0; i < 100; i++) {
    if (fn()) return v.settle();
    await v.after(40);
  }
  assert.fail(what());
};
const isText = (v, host, text) => until(v, () => host.text === text, () => `the file is\n${JSON.stringify(host.text)}\nnot\n${JSON.stringify(text)}`);
/** The blocks of Edit: a name each, `raw:` for one shown as source. */
const blocks = (v) => v.eval(() => {
  const t = window.__fsTestHooks.mdw;
  const out = [];
  t.editor.action((c) => c.get(t.mw.core.editorViewCtx)).state.doc.forEach((n) => out.push(n.type.name === 'fs_raw' ? `raw:${n.attrs.kind}` : n.type.name));
  return out;
});
/** Puts the caret after `needle`. */
const caret = (v, needle) => v.eval((needle) => {
  const t = window.__fsTestHooks.mdw;
  const view = t.editor.action((c) => c.get(t.mw.core.editorViewCtx));
  let at = -1;
  view.state.doc.descendants((n, pos) => { if (at < 0 && n.isText && n.text.includes(needle)) at = pos + n.text.indexOf(needle) + needle.length; });
  view.dispatch(view.state.tr.setSelection(t.mw.proseState.TextSelection.create(view.state.doc, at)));
  view.focus();
}, needle);
const pick = (v, label) => v.eval((label) => [...document.querySelectorAll('.md-tools-menu .fv-menu-item')].find((e) => e.querySelector('.fv-menu-label').textContent === label).click(), label);
const tableTool = async (v, label) => {
  await v.page.click('.md-tools-btn');
  await pick(v, 'Table');
  await pick(v, label);
};

const WIDE = '# T\n\n| Name      |   Qty | Note                 |\n|:----------|------:|----------------------|\n| apple     |    12 | red,  two  spaces    |\n| pear   | 7 |   |\n|plum|100000|a \\| b|\n\nEnd.\n';
const GENERATED = [
  WIDE,
  WIDE.replace(/\n/g, '\r\n'),
  '| a | b |\n| --- | --- |\n| 1 | 2 |\n',
  '|a|b|\n|-|-|\n|1|2|\n|3|4|',
  'a  | b\n---|---\n1  | 2\n3 | 4\n',
  '   | a | b   |\n   |---|:---:|\n   |  1  |  2  |\n   | 3 |     4 |\n\ntext\n',
  '|\ta\t|\tb\t|\n|---|---|\n|\t1\t|\t2\t|\n|  |  |\n',
  '| a  \n|---\n| 1    \n| 22\n',
  '| 日本   | emoji 😀 |\n| ------ | --- |\n| 東京 |   👍🏽   |\n| **b**  | `c d`   |\n| [l](x.md)  |   *i* and ~~s~~ |\n',
  'Text above\n| a  |  b |\n|--|--|\n| 1  |  2 |\n| same | row |\n| same   | row |\n| same | row |\n# Next\n',
  '> [!NOTE]\n> Text.\n',
  '> [!tip]  \n> soft\n> wrapped line\n>\n> second **bold** one\n\nAfter.\n',
  '> [!WARNING]\n>\n> Blank line first.\n>\n> - one\n> - two\n>   - three\n>\n> ```js\n> const a = 1;\n>\n> let b;\n> ```\n',
  '> [!IMPORTANT]\r\n> - a\r\n> - b\r\n>\r\n> 1. x\r\n> 2. y\r\n\r\nEnd.\r\n',
  '> [!CAUTION]\n> ### Title\n> Text with two spaces at the end  \n> next\n> > quote inside\n\n> [!TIP]\n> * star\n> * list\n\n> plain quote\n',
  '> [!NOTE]\n> | a | b |\n> | - | - |\n> | 1 | 2 |\n>\n> Text below.\n',
];

/** In the page: changes every cell row and every text of a note once (each time from the same document) and compares all lines. */
function changeEverywhere(max, loose = false) {
  const t = window.__fsTestHooks.mdw;
  const view = t.editor.action((c) => c.get(t.mw.core.editorViewCtx));
  const start = view.state;
  const source = t.state.model.source;
  const lines = source.split('\n');
  const bad = [];
  const count = { tables: 0, notes: 0, changes: 0 };
  /** Makes a change; `check` gets the lines after it. */
  const change = (what, tr, check) => {
    view.dispatch(tr);
    const { edits, next } = t.computeEdits();
    count.changes++;
    let text = source;
    for (const e of [...edits].sort((a, b) => b.start - a.start)) text = text.slice(0, e.start) + e.text + text.slice(e.end);
    const why = text !== next.source ? 'bookkeeping' : check(text.split('\n'));
    if (why && bad.length < 20) bad.push({ what, why, edits: edits.map((e) => [e.oldText.slice(0, 200), e.text.slice(0, 200)]) });
    view.updateState(start);
  };
  const oneLine = (now) => {
    if (now.length !== lines.length) return `${now.length} lines, not ${lines.length}`;
    const diff = now.map((_, i) => i).filter((i) => now[i] !== lines[i]);
    if (diff.length !== 1) return `${diff.length} lines changed: ${JSON.stringify(diff.slice(0, 4).map((i) => [lines[i], now[i]]))}`;
    const [i] = diff;
    return loose ? '' : now[i].includes('Zq') && now[i].replace(/\s*Zq\s*/, '').replace(/\s+/g, '') === lines[i].replace(/\s+/g, '') ? '' : `line: ${JSON.stringify([lines[i], now[i]])}`;
  };
  /** The lines that are left are the old ones, in order; so many are new and so many are gone. */
  const rows = (fresh, gone) => (now) => {
    let at = 0;
    let added = 0;
    for (const line of now) {
      const found = lines.indexOf(line, at);
      if (found < 0 || found > at + gone) added++;
      else at = found + 1;
    }
    return added <= fresh && now.length === lines.length + fresh - gone ? '' : `${added} new lines, ${now.length} of ${lines.length}`;
  };
  start.doc.forEach((node, pos) => {
    if (node.type.name === 'table') {
      count.tables++;
      const at = [];
      node.forEach((row, o) => at.push({ row, pos: pos + 1 + o }));
      at.forEach(({ row, pos }, r) => {
        if (r > max && r < at.length - 1) return;
        const c = r % row.childCount;
        let cell = pos + 1;
        for (let k = 0; k < c; k++) cell += row.child(k).nodeSize;
        change(`cell ${r},${c} of ${node.textContent.slice(0, 40)}`, start.tr.insertText('Zq', cell + row.child(c).nodeSize - 2), oneLine);
      });
      const last = at[at.length - 1];
      if (at.length > 2) change('delete the last row', start.tr.delete(last.pos, last.pos + last.row.nodeSize), rows(0, 1));
      if (at.length > 1) change('insert a row', start.tr.insert(last.pos, last.row.type.create(null, Array.from({ length: last.row.childCount }, (_, k) => last.row.child(k).type.create(last.row.child(k).attrs, start.schema.nodes.paragraph.create(null, start.schema.text(`Zq${k}`)))))), rows(1, 0));
    } else if (node.type.name === 'fs_note') {
      count.notes++;
      node.descendants((n, o, parent) => {
        if (!n.isTextblock || !n.content.size || /^table/.test(parent.type.name)) return;
        change(`note text ${n.textContent.slice(0, 40)}`, start.tr.insertText(' Zq', pos + 1 + o + n.nodeSize - 1), oneLine);
      });
    }
  });
  return { bad, count };
}

H.suite('markdown Edit: tables with extra spaces and notes (0.2.5)', ({ test }) => {
  test('tables and notes are blocks, not source; weird ones stay source', (h) =>
    open(h, [...GENERATED.slice(2, 9), ...GENERATED.slice(10)].map((t) => t.replace(/\r/g, '').trimEnd()).join('\n\n<!-- -->\n\n') + '\n\n| a | b |\n| - | - |\n| 1 |\n\n| a | b |\n| - | - |\n| 1 | 2 | 3 |\n\n| a | b |\n| - | - |\n\n> [!TIP]\nlazy text\n\n> [!OTHER]\n> x\n', async (v) => {
      const seen = (await blocks(v)).filter((b) => b !== 'raw:html_block');
      assert.deepEqual(seen, ['table', 'table', 'table', 'table', 'paragraph', 'table', 'table', 'table', 'fs_note', 'fs_note', 'paragraph', 'fs_note', 'fs_note', 'paragraph', 'fs_note', 'fs_note', 'blockquote', 'fs_note', 'table', 'raw:table', 'raw:table', 'raw:alert', 'raw:blockquote']);
    }));

  test('each table and note changed in one place: every other line is the same', async (h) => {
    const total = { tables: 0, notes: 0, changes: 0 };
    const samples = ['kitchen-sink.md', 'other.md'].map((f) => fs.readFileSync(path.join(__dirname, '..', 'samples', f), 'utf8'));
    for (const text of [...GENERATED, ...samples]) {
      await open(h, text, async (v) => {
        const { bad, count } = await v.eval(changeEverywhere, 50);
        assert.deepEqual(bad, [], text.slice(0, 200));
        for (const k of Object.keys(total)) total[k] += count[k];
      });
    }
    console.log(`changed: ${JSON.stringify(total)}`);
    assert.ok(total.tables >= 12 && total.notes >= 7 && total.changes >= 70, JSON.stringify(total));
  }, { timeout: 300000 });

  test('random tables: each one changed in one place', async (h) => {
    let seed = 7;
    const rnd = (n) => (seed = (seed * 48271) % 2147483647) % n;
    const pad = () => ' '.repeat([0, 1, 1, 2, 5][rnd(5)]);
    const words = ['a', 'long text here', '12', '**b**', '`x`', 'a \\| b', 'é😀', '東京', '', '[l](u)', '1,000.50', '~~s~~ t'];
    const text = Array.from({ length: 60 }, () => {
      const [cols, rows, left, right] = [1 + rnd(5), 1 + rnd(6), rnd(6) > 0, rnd(6) > 0];
      const line = (cell) => `${left || cols === 1 ? '|' : ''}${Array.from({ length: cols }, (_, c) => (c || left || cols === 1 ? pad() : '') + cell(c) + pad()).join('|')}${right || cols === 1 ? '|' : ''}`;
      const word = (c) => words[rnd(words.length)] || (left && right && cols > 1 && c ? '' : 'w');
      return [line((c) => word(c) || 'h'), line(() => ['-', '---', ':--', '--:', ':-:'][rnd(5)]), ...Array.from({ length: rows }, () => line(word))].join('\n');
    }).join('\n\n') + '\n';
    await open(h, text, async (v) => {
      const kinds = await blocks(v);
      const { bad, count } = await v.eval(changeEverywhere, 50);
      const raws = await v.eval(() => window.__fsTestHooks.mdw.state.model.items.filter((i) => i.raw).map((i) => window.__fsTestHooks.mdw.state.model.source.slice(i.start, i.end)));
      if (raws.length) console.log('as source:', JSON.stringify(raws).slice(0, 1500));
      console.log(`random: ${JSON.stringify(count)}, as source: ${kinds.filter((k) => k !== 'table').length}`);
      assert.deepEqual(bad, []);
      assert.ok(count.tables >= 55, `${count.tables} of 60 are tables`);
    });
  }, { timeout: 120000 });

  test('typing in a cell writes only its line; the cell keeps its width when there is room', (h) =>
    open(h, WIDE, async (v, host) => {
      await caret(v, 'apple');
      await v.page.keyboard.type('s!');
      await isText(v, host, WIDE.replace('| apple     |', '| apples!   |'));
      await caret(v, '12');
      await v.page.keyboard.type('3');
      await isText(v, host, WIDE.replace('| apple     |    12 |', '| apples!   |   123 |'));
      await caret(v, '100000');
      await v.page.keyboard.type('0');
      await isText(v, host, WIDE.replace('| apple     |    12 |', '| apples!   |   123 |').replace('100000', '1000000'));
      assert.equal(host.edits.flat().every((e) => !/\n/.test(e.oldText + e.text)), true, 'one line each');
      assert.deepEqual(host.refused, []);
    }));

  test('rows and columns with the table tools: what stays keeps its spaces', (h) =>
    open(h, WIDE, async (v, host) => {
      await caret(v, 'pear');
      await tableTool(v, 'Move row up');
      await isText(v, host, WIDE.replace(/(\| apple.*\n)(\| pear.*\n)/, '$2$1'));
      await caret(v, 'pear');
      await tableTool(v, 'Move row down');
      await isText(v, host, WIDE);
      await caret(v, 'pear');
      await tableTool(v, 'Insert row below');
      await isText(v, host, WIDE.replace('| pear   | 7 |   |\n', '| pear   | 7 |   |\n|        |   |   |\n'));
      await tableTool(v, 'Delete row');
      await isText(v, host, WIDE);
      await caret(v, 'pear');
      await tableTool(v, 'Move column right');
      await isText(v, host, '# T\n\n|   Qty | Name      | Note                 |\n|------:|:----------|----------------------|\n|    12 | apple     | red,  two  spaces    |\n| 7 | pear   |   |\n|100000|plum|a \\| b|\n\nEnd.\n');
      await caret(v, 'pear');
      await tableTool(v, 'Delete column');
      await isText(v, host, '# T\n\n|   Qty | Note                 |\n|------:|----------------------|\n|    12 | red,  two  spaces    |\n| 7 |   |\n|100000|a \\| b|\n\nEnd.\n');
      await caret(v, '12');
      await tableTool(v, 'Align column');
      await pick(v, 'Center');
      await isText(v, host, '# T\n\n|   Qty | Note                 |\n|:-----:|----------------------|\n|    12 | red,  two  spaces    |\n| 7 |   |\n|100000|a \\| b|\n\nEnd.\n');
      assert.deepEqual(host.refused, []);
    }));

  test('a table changed in the same moment as the text beside it', (h) =>
    open(h, WIDE, async (v, host) => {
      await v.eval(() => {
        const t = window.__fsTestHooks.mdw;
        const view = t.editor.action((c) => c.get(t.mw.core.editorViewCtx));
        const { tr, schema, doc } = view.state;
        let cell = 0;
        doc.descendants((n, pos) => { if (n.isText && n.text === 'pear') cell = pos + 4; });
        tr.insertText('s', cell);
        tr.insert(tr.mapping.map(doc.child(0).nodeSize), schema.nodes.paragraph.create(null, schema.text('New.')));
        view.dispatch(tr);
      });
      const text = WIDE.replace('# T\n', '# T\n\nNew.\n').replace('| pear   |', '| pears  |');
      await isText(v, host, text);
      await caret(v, '7');
      await v.page.keyboard.type('7');
      await isText(v, host, text.replace('| 7 |', '| 77 |'));
    }));

  test('a note: typing, Enter, leaving it and taking the note away', (h) =>
    open(h, 'Top.\n\n> [!tip]  \n> One line   \n> two\n>\n> - item\n\nEnd.\n', async (v, host) => {
      const shown = await v.eval(() => {
        const el = document.querySelector('.ProseMirror .markdown-alert');
        return [el.querySelector('.markdown-alert-title').textContent, el.getAttribute('aria-label'), getComputedStyle(el).borderTopWidth, el.querySelector('.markdown-alert-title').offsetHeight > 10];
      });
      assert.deepEqual(shown, ['Tip', 'Tip', '1px', true]);
      await caret(v, 'two');
      await v.page.keyboard.type('!');
      await isText(v, host, 'Top.\n\n> [!tip]  \n> One line   \n> two!\n>\n> - item\n\nEnd.\n');
      await v.page.keyboard.press('Enter');
      await v.page.keyboard.type('three');
      await isText(v, host, 'Top.\n\n> [!tip]  \n> One line   \n> two!\n>\n> three\n>\n> - item\n\nEnd.\n');
      await caret(v, 'End.');
      await v.page.keyboard.type('.');
      await isText(v, host, 'Top.\n\n> [!tip]  \n> One line   \n> two!\n>\n> three\n>\n> - item\n\nEnd..\n');
      assert.deepEqual(host.refused, []);
      assert.match(M.renderMarkdown(host.text).html, /markdown-alert-tip/);
    }));

  test('Enter in an empty last line leaves the note; Backspace at its start takes it away', (h) =>
    open(h, '> [!NOTE]\n> Text.\n\nEnd.\n', async (v, host) => {
      await caret(v, 'Text.');
      await v.page.keyboard.press('Enter');
      await v.page.keyboard.press('Enter');
      await v.page.keyboard.type('Out');
      await isText(v, host, '> [!NOTE]\n> Text.\n\nOut\n\nEnd.\n');
      await caret(v, 'Text.');
      for (const _ of 'Text.') await v.page.keyboard.press('ArrowLeft');
      await v.page.keyboard.press('Backspace');
      await isText(v, host, 'Text.\n\nOut\n\nEnd.\n');
    }));

  test('what stands first in a note never joins its mark', (h) =>
    open(h, '> [!NOTE]\n> Text.\n', async (v, host) => {
      for (const [make, want] of [
        ['return [n.hr.create(), p("x")]', '> [!NOTE]\n>\n> ***\n>\n> x\n'],
        ['return [n.ordered_list.create({ order: 3 }, n.list_item.create({ listType: "ordered", label: "3." }, p("x")))]', '> [!NOTE]\n>\n> 3. x\n'],
        ['return [n.heading.create({ level: 2 }, v.state.schema.text("H")), p("x")]', '> [!NOTE]\n> ## H\n>\n> x\n'],
        ['return [p("===")]', null],
      ]) {
        await v.eval(`(() => { const t = window.__fsTestHooks.mdw; const v = t.editor.action((c) => c.get(t.mw.core.editorViewCtx)); const n = v.state.schema.nodes; const p = (s) => n.paragraph.create(null, v.state.schema.text(s));
          const kids = (() => { ${make} })(); const note = v.state.doc.firstChild; v.dispatch(v.state.tr.replaceWith(1, note.nodeSize - 1, kids)); })()`);
        if (want) await isText(v, host, want);
        else await v.after(800);
        assert.match(M.renderMarkdown(host.text).html, /markdown-alert-note/, host.text);
      }
    }));

  test('a note moves as one part with its own text', (h) =>
    open(h, 'A\n\n> [!NOTE]  \n> Text.  \n> more\n\nB\n', async (v, host) => {
      await caret(v, 'Text.');
      await v.page.keyboard.down('Alt');
      await v.page.keyboard.press('ArrowDown');
      await v.page.keyboard.up('Alt');
      await isText(v, host, 'A\n\nB\n\n> [!NOTE]  \n> Text.  \n> more\n');
      await v.settle();
      assert.match(await v.eval(() => document.querySelector('.md-app [role="status"].fv-sr-only')?.textContent ?? ''), /note callout|Moved|moved|^$/i);
    }));

  test('a pause after a space keeps the spaces of the other cells and the lines of a note', (h) =>
    open(h, WIDE + '\n> [!TIP]\n> one  \n> second\n> \n> three  \n> - item \n', async (v, host) => {
      await caret(v, 'apple');
      await v.page.keyboard.type(' pie ');
      let text = host.text;
      await until(v, () => host.edits.length > 0, () => 'no edit');
      assert.equal(host.text, text = text.replace('| apple     |', '| apple pie |'));
      await caret(v, 'second');
      await v.page.keyboard.type(' x ');
      await isText(v, host, text = text.replace('> second\n', '> second x \n'));
      await v.page.keyboard.type('y');
      await isText(v, host, text.replace('> second x \n', '> second x y\n'));
      assert.deepEqual(host.refused, []);
    }));

  test('a "|" or "<" with a space after it stays text, in a cell and in a note', (h) =>
    open(h, '| a | b |\n| - | - |\n| 1 | 2 |\n\n> [!TIP]\n> t\n', async (v, host) => {
      await caret(v, 'a');
      await v.page.keyboard.type('|x ');
      await isText(v, host, '| a\\|x | b |\n| - | - |\n| 1 | 2 |\n\n> [!TIP]\n> t\n');
      await caret(v, 't');
      await v.page.keyboard.type('<b> ');
      await isText(v, host, '| a\\|x | b |\n| - | - |\n| 1 | 2 |\n\n> [!TIP]\n> t\\<b> \n');
      assert.deepEqual(host.refused, []);
    }));

  test('Backspace takes a note away: blocks without a blank line between them, and a list beside it', async (h) => {
    await open(h, '> [!NOTE]\n> Text.  \n> more\n> #### Title\n> End. \n> - item\n\nB\n', async (v, host) => {
      await caret(v, 'Text.');
      for (const _ of 'Text.') await v.page.keyboard.press('ArrowLeft');
      await v.page.keyboard.press('Backspace');
      await isText(v, host, 'Text.  \nmore\n\n#### Title\n\nEnd. \n\n- item\n\nB\n');
    });
    await open(h, '- a\n\n> [!NOTE]\n> Text.\n>\n> - b\n\n- c\n', async (v, host) => {
      await caret(v, 'Text.');
      for (const _ of 'Text.') await v.page.keyboard.press('ArrowLeft');
      await v.page.keyboard.press('Backspace');
      await isText(v, host, '- a\n\nText.\n\n- b\n\n- c\n');
      assert.deepEqual(host.refused, []);
    });
  });

  test('what is changed below a line of a note with spaces at its end leaves them', async (h) => {
    await open(h, '> [!NOTE]\n> Text.  \n', async (v, host) => {
      await caret(v, 'Text.');
      await v.page.keyboard.press('Enter');
      await v.page.keyboard.type('New');
      await isText(v, host, '> [!NOTE]\n> Text.  \n>\n> New\n');
    });
    await open(h, '> [!NOTE]\n> - one  \n> - two\n', async (v, host) => {
      await caret(v, 'two');
      await v.page.keyboard.type('!');
      await isText(v, host, '> [!NOTE]\n> - one  \n> - two!\n');
    });
  });

  for (const [what, html, plain, want] of [
    ['one cell of a spreadsheet', '<table><tr><td>x</td></tr></table>', 'x\r\n', 'x'],
    ['cells of a spreadsheet', '<table><tr><td>x|</td><td>y</td></tr><tr><td>z</td><td>w</td></tr></table>', 'x|\ty\r\nz\tw\r\n', 'x\\| y z w'],
    ['lines of text', '', 'x\ny\n', 'x y'],
    ['bold text', '<p><b>x</b> y</p>', 'x y', '**x** y'],
  ]) {
    test(`paste in a cell: ${what}; the table stays one table`, (h) =>
      open(h, '|a|b  |\n|-|-|\n|1|2  |\n|3|4|\n', async (v, host) => {
        await caret(v, '1');
        await v.eval((html, plain) => {
          const clipboardData = new DataTransfer();
          if (html) clipboardData.setData('text/html', html);
          clipboardData.setData('text/plain', plain);
          document.querySelector('.ProseMirror td p').dispatchEvent(new ClipboardEvent('paste', { clipboardData, bubbles: true, cancelable: true }));
        }, html, plain);
        await isText(v, host, `|a|b  |\n|-|-|\n|1${want}|2  |\n|3|4|\n`);
      }));
  }

  test('several rows changed at once: each one keeps its own spaces', (h) =>
    open(h, '|n|t|\n|-|-|\n|1  |a|\n|    2|b|\n| 3 |c|\n', async (v, host) => {
      await v.eval(() => {
        const t = window.__fsTestHooks.mdw;
        const view = t.editor.action((c) => c.get(t.mw.core.editorViewCtx));
        const { tr, schema } = view.state;
        view.state.doc.descendants((n, pos) => { if (n.isText && /\d/.test(n.text)) tr.replaceWith(pos, pos + 1, schema.text(String(+n.text + 1))); });
        const at = [];
        tr.doc.descendants((n, pos) => { if (n.isText && /^[abc]$/.test(n.text)) at.push(pos); });
        for (const pos of at) tr.replaceWith(pos, pos + 1, schema.text('z'));
        view.dispatch(tr);
      });
      await isText(v, host, '|n|t|\n|-|-|\n|2  |z|\n|    3|z|\n| 4 |z|\n');
    }));

  test('a very long run of spaces in a cell does not stop the page', (h) =>
    open(h, `| a |\n| - |\n| x${' '.repeat(100000)}y |\n`, async (v) => {
      const ms = await v.eval(() => {
        const t = window.__fsTestHooks.mdw;
        const view = t.editor.action((c) => c.get(t.mw.core.editorViewCtx));
        view.dispatch(view.state.tr.insertText('b', 4));
        const from = performance.now();
        t.computeEdits();
        return performance.now() - from;
      });
      assert.ok(ms < 3000, `${Math.round(ms)} ms`);
    }));

  if (process.env.FS_MD_CORPUS) {
    test('every table and note of a folder of files', async (h) => {
      const files = fs.readdirSync(process.env.FS_MD_CORPUS, { recursive: true }).filter((f) => /\.md$/i.test(f)).map((f) => path.join(process.env.FS_MD_CORPUS, f));
      const total = { files: 0, tables: 0, notes: 0, changes: 0, rawTables: 0, rawNotes: 0, failed: 0 };
      for (const file of files) {
        const text = fs.readFileSync(file, 'utf8');
        if (text.length > 400_000 || !M.markdownBlocks(text).some((b) => /^(table|alert)$/.test(b.kind))) continue;
        total.files++;
        try {
          await open(h, text, async (v, host) => {
            const kinds = await blocks(v);
            total.rawTables += kinds.filter((k) => k === 'raw:table').length;
            total.rawNotes += kinds.filter((k) => k === 'raw:alert').length;
            const { bad, count } = await v.eval(changeEverywhere, 4, true);
            for (const k of Object.keys(count)) total[k] += count[k];
            if (bad.length) (total.failed += bad.length), console.log(file, JSON.stringify(bad.slice(0, 2)));
            const raw = await v.eval(() => window.__fsTestHooks.mdw.state.model.stats?.fails.filter((f) => /table|alert/.test(f.kind)).slice(0, 2));
            if (raw?.length) console.log('SOURCE', file, JSON.stringify(raw));
            assert.equal(host.text, text);
          }, { ignoreErrors: /./ });
        } catch (err) {
          total.failed++;
          console.log('ERROR', file, String(err.message).slice(0, 300));
        }
      }
      console.log(`corpus: ${JSON.stringify(total)}`);
      assert.equal(total.failed, 0);
    }, { timeout: 1200000 });
  }
});
