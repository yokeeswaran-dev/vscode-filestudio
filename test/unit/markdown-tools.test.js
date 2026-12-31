// Markdown tools that change the source (0.2.5): planMdToc (table of contents) and planMdTidyTable.
const { test } = require('node:test');
const assert = require('node:assert/strict');

const { planMdFootnote, planMdToc, planMdTidyTable, planMdFrontMatter, markdownFrontMatter, markdownLinks, markdownAnchors, applyMdTextEdits, renderMarkdown } = require('../.out/markdown.js');

const lines = (...l) => l.join('\n');
const run = (plan, src, line, eol = '\n') => {
  const r = plan(src, line, eol);
  assert.ok(!r.reason, r.reason);
  return applyMdTextEdits(src, r.edits);
};
const toc = (src, line, eol) => run(planMdToc, src, line, eol);
const tidy = (src, line, eol) => run(planMdTidyTable, src, line, eol);

// ----- table of contents -----

test('toc: goes below the heading at the cursor, one link per heading, without the only title', () => {
  const src = lines('# Title', '', 'Intro.', '', '## One', '', '### One a', '', '## Two', '');
  assert.equal(
    toc(src, 0),
    lines('# Title', '', '<!-- toc -->', '', '- [One](#one)', '  - [One a](#one-a)', '- [Two](#two)', '', '<!-- tocstop -->', '', 'Intro.', '', '## One', '', '### One a', '', '## Two', ''),
  );
});

test('toc: goes above a paragraph, a list or a table at the cursor, never inside it', () => {
  for (const block of ['Some\ntext', '- a\n- b', '| a |\n| - |\n| 1 |', '```\ncode\n```']) {
    const src = `# T\n\n${block}\n\n## One\n`;
    assert.equal(toc(src, 3), `# T\n\n<!-- toc -->\n\n- [One](#one)\n\n<!-- tocstop -->\n\n${block}\n\n## One\n`);
  }
});

test('toc: never above the front matter; works without a line break at the end and on the first line', () => {
  assert.match(toc('---\na: 1\n---\n\n## One\n', 1), /^---\na: 1\n---\n\n<!-- toc -->\n\n- \[One\]\(#one\)\n\n<!-- tocstop -->\n\n## One\n$/);
  assert.equal(toc('## One', 0), '## One\n\n<!-- toc -->\n\n- [One](#one)\n\n<!-- tocstop -->');
  assert.match(toc('text\n\n## One', 0), /^<!-- toc -->/);
});

test('toc: every added line break is the one of the file', () => {
  const out = toc('# T\r\n\r\n## One\r\n\r\n## Two\r\n', 0, '\r\n');
  assert.ok(!/(?<!\r)\n/.test(out));
});

test('toc: an update changes only the changed links; bullet and marks stay; a second run changes nothing', () => {
  const src = lines('# T', '', '<!-- TOC -->', '* [Old](#old)', '* [Two](#two)', '', '<!-- /TOC -->', '', '## New', '', '## Two', '');
  const r = planMdToc(src, 0, '\n');
  assert.equal(r.done, 'Updated the table of contents.');
  assert.deepEqual(r.edits.map((e) => [e.oldText, e.text]), [['* [Old](#old)', '* [New](#new)']]);
  const out = applyMdTextEdits(src, r.edits);
  assert.deepEqual(planMdToc(out, 9, '\n').edits, []);
});

test('toc: an empty place between the marks is filled', () => {
  assert.equal(toc('<!-- toc -->\n\n<!-- tocstop -->\n\n## A\n', 4), '<!-- toc -->\n\n- [A](#a)\n\n<!-- tocstop -->\n\n## A\n');
});

test('toc: refuses when there is no heading, no end mark, or other text between the marks', () => {
  assert.match(planMdToc('text\n', 0, '\n').reason, /no headings/);
  assert.match(planMdToc('# Only title\n', 0, '\n').reason, /no headings/);
  assert.match(planMdToc('<!-- toc -->\n\n- a\n\n## A\n', 0, '\n').reason, /tocstop/);
  assert.match(planMdToc('<!-- toc -->\n\nMy text\n\n<!-- tocstop -->\n\n## A\n', 0, '\n').reason, /other text/);
});

test('toc: marks inside a code block are not marks', () => {
  assert.match(toc('## A\n\n```\n<!-- toc -->\n```\n', 0), /^## A\n\n<!-- toc -->\n\n- \[A\]\(#a\)/);
});

test('toc: names with Markdown letters show as they are, and every link goes to its heading', () => {
  const src = '## `code` and *star* [x](http://a.b)\n\n## a_b _c_ \\<b\\> $5 & &amp;amp;\n\n## Dup\n\n## Dup\n\n## தமிழ் 日本\n\n## 1. First\n';
  const before = renderMarkdown(src).html;
  const html = renderMarkdown(toc(src, 0)).html;
  const text = (h) => h.replace(/<[^>]+>/g, '').trim();
  const heads = [...before.matchAll(/<h2[^>]*id="([^"]+)"[^>]*>(.*?)<\/h2>/gs)].map((m) => [m[1], text(m[2])]);
  const links = [...html.split('</ul>')[0].matchAll(/<a[^>]*href="#([^"]+)"[^>]*>(.*?)<\/a>/gs)].map((m) => [decodeURIComponent(m[1]), text(m[2])]);
  assert.equal(heads.length, 6);
  assert.deepEqual(links.map((l) => l[1]), heads.map((h) => h[1]));
  assert.equal(new Set(links.map((l) => l[0])).size, 6);
});

// ----- tidy a table -----

test('tidy: straight columns, alignment kept, only changed lines are written', () => {
  const src = lines('x', '', 'a|b|c', ':-|:-:|--:', '1|2|3', 'long cell|x|12345', '', 'y', '');
  assert.equal(
    tidy(src, 4),
    lines('x', '', '| a         |  b  |     c |', '| :-------- | :-: | ----: |', '| 1         |  2  |     3 |', '| long cell |  x  | 12345 |', '', 'y', ''),
  );
  const done = tidy(src, 4);
  assert.deepEqual(planMdTidyTable(done, 4, '\n'), { edits: [], done: 'The table is tidy already.' });
  assert.equal(planMdTidyTable(done.replace('| 1         |', '|1|'), 4, '\n').edits.length, 1);
});

test('tidy: an escaped line stays, short rows are filled, cells too many stay', () => {
  assert.equal(tidy('| a\\|b | c |\n|---|---|\n| 1 |\n| 1 | 2 | extra |\n', 0), '| a\\|b | c |\n| ---- | - |\n| 1    |   |\n| 1    | 2 | extra |\n');
});

test('tidy: Chinese letters and emoji take two places', () => {
  assert.equal(tidy('|日本|b|\n|-|-|\n|a|👍🏽|\n', 0), '| 日本 | b  |\n| ---- | -- |\n| a    | 👍🏽 |\n');
});

test('tidy: a very long cell does not widen the other rows', () => {
  const long = 'x'.repeat(200);
  assert.equal(tidy(`|a|\n|-|\n|${long}|\n|b|\n`, 0), `| a |\n| - |\n| ${long} |\n| b |\n`);
});

test('tidy: a table in a list or quote keeps what is before it; CRLF and BOM stay', () => {
  assert.equal(tidy('- |a|b|\n  |-|-|\n  |1|2|\n', 2), '- | a | b |\n  | - | - |\n  | 1 | 2 |\n');
  assert.equal(tidy('> |a|b|\n> |-|-|\n> |1|2|\n', 0), '> | a | b |\n> | - | - |\n> | 1 | 2 |\n');
  assert.equal(tidy('\ufeff|a|\r\n|-|\r\n|1|\r\n', 0, '\r\n'), '\ufeff| a |\r\n| - |\r\n| 1 |\r\n');
});

test('tidy: a table in a quote without a space after the >', () => {
  const text = '>|a|b|\n>|-|-|\n>|1|long|\n';
  assert.equal(tidy(text, 2), '>| a | b    |\n>| - | ---- |\n>| 1 | long |\n');
});

test('tidy: refuses outside a table and in a code block', () => {
  for (const [src, line] of [['a\n\n|a|\n|-|\n', 0], ['```\n|a|\n|-|\n```\n', 1]]) assert.match(planMdTidyTable(src, line, '\n').reason, /cursor in a table/);
});

// ----- footnote -----

test('footnote: the next free number at the place, its text at the end of the file', () => {
  const note = (src, line, ch, eol = '\n') => {
    const r = planMdFootnote(src, line, ch, eol);
    return r.reason ?? applyMdTextEdits(src, r.edits);
  };
  assert.equal(note('# T\n\nOne two.\n', 2, 3), '# T\n\nOne[^1] two.\n\n[^1]: Text\n');
  assert.equal(note('One', 0, 3), 'One[^1]\n\n[^1]: Text');
  assert.equal(note('One[^2] two\r\n\r\n[^2]: b\r\n', 0, 11, '\r\n'), 'One[^2] two[^3]\r\n\r\n[^2]: b\r\n\r\n[^3]: Text\r\n');
  assert.equal(note('| a |\n| - |\n| b |\n', 2, 3), '| a |\n| - |\n| b[^1] |\n\n[^1]: Text\n');
  for (const [src, line, ch] of [['```\ncode\n```\n', 1, 2], ['a `code` b\n', 0, 5], ['a\n\n```\nopen', 0, 1], ['<p>a</p>\n', 0, 4], ['', 0, 0], ['a\n\n\n', 2, 0], ['a \\', 0, 3]]) assert.match(note(src, line, ch), /^(A footnote cannot|Put the cursor)/, src);
});

// ----- links -----

test('links: Markdown, references, HTML and lists with their line; not in code or a comment', () => {
  const src = lines('# A', '', '[a](x.md) and', '![p](p.png "t") [r][ref]', '', '<img src="h.png"> <a href=\'u.md#a&amp;b\'>u</a>', '', '- x', '- [l](l.md)', '', '`[no](no.md)`', '', '<!-- <a href="no.md"> -->', '', '```', '[no](no.md)', '```', '', '<div>', '<img alt="a > b"', '  src=raw.png>', '</div>', '', '[ref]: ref.md', '');
  assert.deepEqual(markdownLinks(src).map((l) => `${l.line} ${l.href}${l.picture ? ' picture' : ''}`), ['2 x.md', '3 p.png picture', '3 ref.md', '5 h.png picture', '5 u.md#a&b', '8 l.md', '19 raw.png picture']);
  assert.deepEqual([...markdownAnchors('# A b\n\n## A b\n\n<a id="Own"></a>\n\n<h2 name=x>y</h2>\n')].sort(), ['a-b', 'a-b-1', 'own', 'x']);
});

test('links: many open tags do not make it slow', () => {
  const t0 = Date.now();
  markdownLinks(`<div>\n${'<a "'.repeat(50_000)}\n</div>\n`);
  markdownAnchors(`<div>\n${'<a '.repeat(100_000)}\n</div>\n`);
  assert.ok(Date.now() - t0 < 3000, `${Date.now() - t0} ms`);
});

// ----- front matter -----

const front = (src, changes, eol = '\n') => {
  const r = planMdFrontMatter(src, changes, eol);
  return r.reason ?? applyMdTextEdits(src, r.edits);
};

test('front matter: the fields of the form', () => {
  assert.deepEqual(markdownFrontMatter('---\na: 1 # c\nb: false\nc: [x, "y"]\nd:\n  - p\ne: >\n  long\nf:\n  g: 1\n---\n').fields.map((f) => `${f.name} ${f.kind} ${f.locked ? 'locked' : f.value}`), ['a text 1', 'b flag false', 'c list x, y', 'd list p', 'e text locked', 'f text locked']);
  assert.deepEqual(markdownFrontMatter('# T\n'), { fields: [] });
  assert.match(markdownFrontMatter('---\na: 1\na: 2\n---\n').reason, /not a plain list/);
});

test('front matter: only the changed line changes; quotes, comments and the list style stay; values are quoted when YAML needs it', () => {
  const src = "---\r\na: 'it''s' # c\r\nb: x\r\ntags: [p, q]\r\n---\r\n\r\ntext\r\n";
  assert.equal(front(src, [{ name: 'a', value: "that's" }], '\r\n'), src.replace("'it''s'", "'that''s'"));
  for (const [value, yaml] of [['a: b', '"a: b"'], ['# x', '"# x"'], ['say "hi"', 'say "hi"'], ['"q" \\', '"\\"q\\" \\\\"'], ['- x', '"- x"'], ['', ''], ['2026-01-01', '2026-01-01'], ['@me', '"@me"']]) {
    const out = front(src, [{ name: 'b', value }], '\r\n');
    assert.equal(out, src.replace('b: x', `b:${yaml && ' '}${yaml}`), value);
    assert.equal(markdownFrontMatter(out).fields[1].value, value);
  }
  assert.equal(front(src, [{ name: 'tags', value: 'q, r s' }], '\r\n'), src.replace('[p, q]', '[q, r s]'));
  assert.equal(front(src, [{ name: 'b', value: null }, { name: 'new', value: 'n' }], '\r\n'), src.replace('b: x\r\n', '').replace('[p, q]\r\n', '[p, q]\r\nnew: n\r\n'));
});

test('front matter: made when there is none; a second name, a bad name and two lines are refused; no change writes nothing', () => {
  assert.equal(front('# T\n', [{ name: 'tags', value: 'a, b' }]), '---\ntags: [a, b]\n---\n\n# T\n');
  assert.equal(front('', [{ name: 'title', value: 'x' }]).startsWith('---\ntitle: x\n---\n'), true);
  for (const changes of [[{ name: 'a', value: '1' }, { name: 'a', value: '2' }], [{ name: 'a: b', value: '1' }], [{ name: '- a', value: '1' }], [{ name: 'a', value: '1\n2' }]]) assert.ok(planMdFrontMatter('# T\n', changes, '\n').reason, JSON.stringify(changes));
  assert.deepEqual(planMdFrontMatter('---\na: 1\n---\n', [{ name: 'a', value: '1' }], '\n').edits, []);
});

test('front matter: items that did not change keep their quotes and aliases', () => {
  assert.equal(front('---\ntags: ["2024", \'true\', it, 1.10]\n---\n', [{ name: 'tags', value: '2024, true, 1.10, b' }]), '---\ntags: ["2024", \'true\', 1.10, b]\n---\n');
  assert.equal(front('---\ntags: [*t, a]\n---\n', [{ name: 'tags', value: '*t, a, *b, don\'t' }]), '---\ntags: [*t, a, "*b", "don\'t"]\n---\n');
  assert.equal(markdownFrontMatter('---\ntags: [" a", b]\n---\n').fields[0].locked, true, 'the form would cut the space');
});

test('front matter: a list in a list, a list of maps: not changed into a text', () => {
  for (const value of ['[[1, 2], [3]]', '[{name: a}, b]', '[a, {b: c}]']) {
    const src = `---\nx: ${value}\n---\n`;
    assert.equal(markdownFrontMatter(src).fields[0].locked, true, value);
    assert.equal(front(src, [{ name: 'x', value: 'y' }]), src, value);
  }
});

test('front matter: character codes in quotes are read, not lost; control characters are refused', () => {
  const src = '---\na: "caf\\u00e9 \\x41 \\U0001F600 \\ud83d\\ude00"\n---\n';
  assert.equal(markdownFrontMatter(src).fields[0].value, 'café A 😀 😀');
  assert.equal(front(src, [{ name: 'a', value: 'café B' }]), '---\na: "café B"\n---\n');
  assert.equal(markdownFrontMatter('---\na: "\\UFFFFFFFF"\n---\n').fields.length, 1);
  assert.ok(planMdFrontMatter(src, [{ name: 'a', value: 'x\x07' }], '\n').reason);
});

test('front matter: an empty field with a comment, and an empty or plain field that is usually a list', () => {
  assert.equal(front('---\ntitle: # yours\ntags:\n---\n', [{ name: 'title', value: 'New' }, { name: 'tags', value: 'a, b' }]), '---\ntitle: New # yours\ntags: [a, b]\n---\n');
  assert.equal(front('---\ntags: foo\n---\n', [{ name: 'tags', value: 'foo,bar' }]), '---\ntags: foo,bar\n---\n');
});

test('front matter: an anchor that is still used is not taken out', () => {
  assert.match(planMdFrontMatter('---\na: &x foo\nb: *x\n---\n', [{ name: 'a', value: null }], '\n').reason, /"x"/);
  assert.equal(front('---\na: &x foo\nb: *x\n---\n', [{ name: 'a', value: null }, { name: 'b', value: null }]), '---\n---\n');
  assert.equal(front('---\na: &x foo\nb: 1\n---\n', [{ name: 'a', value: null }]), '---\nb: 1\n---\n');
});

test('front matter: one that FileStudio cannot read (TOML, other YAML, not closed) does not get a second one above it', () => {
  for (const src of ['+++\ntitle = "a"\n+++\n\n# T\n', '---\nog:title: a\ntitle: b\n---\n', '---\r\n{title: a}\r\n---\r\n', '---\ntitle: a\n']) {
    assert.match(markdownFrontMatter(src).reason ?? '', /Change it in the text/, src);
    assert.ok(planMdFrontMatter(src, [{ name: 'title', value: 'x' }], '\n').reason, src);
  }
  assert.deepEqual(markdownFrontMatter('---\n\ntext\n'), { fields: [] }, 'a line at the start is no front matter');
});

test('links: very many links in one HTML block do not make it slow', () => {
  const t0 = Date.now();
  const links = markdownLinks(`<div>\n${'<a href="x.md">x</a>\n'.repeat(50_000)}</div>\n`);
  assert.deepEqual([links.length, links[0].line, links.at(-1).line], [50_000, 1, 50_000]);
  assert.ok(Date.now() - t0 < 5000, `${Date.now() - t0} ms`);
});
