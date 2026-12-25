// The Preview follows VS Code's Markdown preview settings (0.2.2, SPEC-0.2.2-md-preview-parity M7): breaks, linkify and
// typographer are options of one rendering. The blocks Edit mode works on never depend on them. Run with `npm test`.
'use strict';
const { test } = require('node:test');
const assert = require('node:assert/strict');
const fs = require('node:fs');
const path = require('node:path');

const { renderMarkdown, markdownBlocks, markdownHeadings, applyMdTextEdits, verifyMdEdit } = require('../.out/markdown.js');

const DOC = [
  '# "Quotes" -- and (c)...',
  '',
  'one "line"',
  'two https://example.com/x -- end...',
  '',
  '- item a',
  '  more',
  '- [ ] task www.example.com',
  '',
  '```',
  'code "x" -- y',
  '```',
  '',
].join('\n');

test('M7: without options the output is the same as before (breaks off, linkify on, typographer off)', () => {
  const plain = renderMarkdown(DOC).html;
  assert.equal(renderMarkdown(DOC, { breaks: false, linkify: true, typographer: false }).html, plain);
  assert.doesNotMatch(plain, /<br/);
  assert.match(plain, /<a href="https:\/\/example\.com\/x"/);
  assert.match(plain, /one &quot;line&quot;/);
});

test('M7: breaks makes every line break of a paragraph a <br>', () => {
  const html = renderMarkdown(DOC, { breaks: true }).html;
  assert.match(html, /one &quot;line&quot;<br>\n/);
  assert.match(html, /item a<br>\n/);
});

test('M7: linkify off leaves plain addresses as text; written links stay links', () => {
  const html = renderMarkdown(`${DOC}\n[site](https://example.com/y)\n`, { linkify: false }).html;
  assert.doesNotMatch(html, /href="https?:\/\/(www\.)?example\.com(\/x)?"/);
  assert.match(html, /<a href="https:\/\/example\.com\/y"/);
});

test('M7: typographer makes quotes, dashes and symbols; code is not changed, heading ids stay the same', () => {
  const result = renderMarkdown(DOC, { typographer: true });
  assert.match(result.html, /one “line”/);
  assert.match(result.html, /– end…/);
  assert.match(result.html, /code &quot;x&quot; -- y/);
  assert.deepEqual(result.toc.map((t) => t.slug), renderMarkdown(DOC).toc.map((t) => t.slug), 'links to headings keep working');
  assert.deepEqual(result.toc.map((t) => t.slug), markdownHeadings(DOC).map((t) => t.slug));
  assert.equal(result.toc[0].text, '“Quotes” – and ©…', 'the table of contents shows the heading as the page does');
  const escaped = '# a\\_b -- c\\*';
  assert.equal(renderMarkdown(escaped, { typographer: true }).toc[0].slug, renderMarkdown(escaped).toc[0].slug);
});

test('M7: options of one rendering do not leak into the next one; task markers stay the same', () => {
  const before = renderMarkdown(DOC);
  const all = renderMarkdown(DOC, { breaks: true, linkify: false, typographer: true });
  assert.deepEqual(all.tasks, before.tasks);
  assert.deepEqual(renderMarkdown(DOC), before);
});

test('M7: the block map and the edit check of Edit mode do not depend on the preview settings (all samples)', () => {
  const dir = path.join(__dirname, '..', 'samples');
  const texts = [DOC, ...fs.readdirSync(dir).filter((f) => /\.md$/.test(f)).map((f) => fs.readFileSync(path.join(dir, f), 'utf8'))];
  const settings = { breaks: true, linkify: false, typographer: true };
  for (const text of texts) {
    // a different text in between, so the kept parse is not simply reused
    const other = (i) => markdownBlocks(`x${i}\n`);
    const before = markdownBlocks(text, { contextCheck: true });
    renderMarkdown(text, settings);
    [1, 2, 3].forEach(other);
    assert.deepEqual(markdownBlocks(text, { contextCheck: true }), before);
  }
  const at = DOC.indexOf('one');
  const edits = [{ start: at, end: at + 3, oldText: 'one', text: 'ONE' }];
  const next = applyMdTextEdits(DOC, edits);
  assert.equal(next, DOC.replace('one', 'ONE'));
  assert.deepEqual(verifyMdEdit(DOC, edits, next), { ok: true, bad: [] });
});
