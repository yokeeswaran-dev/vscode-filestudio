// Markdown Preview (0.2.2): the buttons of a code block (copy in reach, wrap long lines) and an image in full screen.
'use strict';
const assert = require('node:assert/strict');
const zlib = require('node:zlib');
const H = require('./harness');
const { mdHost } = require('./md-host');

const sleep = (ms) => new Promise((r) => setTimeout(r, ms));
const LONG = 'x = "' + 'long words of a line that does not fit '.repeat(12) + '"';
const CODE = Array.from({ length: 200 }, (_, i) => (i % 5 === 3 ? `${i} ${LONG}` : `const line${i} = ${i};`)).join('\n');
const DOC = `# Code\n\nBefore.\n\n\`\`\`js\n${CODE}\n\`\`\`\n\nBetween.\n\n\`\`\`js\nshort\n\`\`\`\n\n${'Text after.\n\n'.repeat(40)}`;
/** Over 300,000 characters of HTML: the blocks are laid out only near the view. */
const LARGE = `# Large\n\n${Array.from({ length: 1500 }, (_, i) => `Paragraph ${i} ${'with some text '.repeat(14)}`).join('\n\n')}\n\n\`\`\`js\n${CODE}\n\`\`\`\n\nEnd.\n\n${'Tail.\n\n'.repeat(60)}`;

/** Page code: the code block `n` and its buttons against the view. */
const measure = (view, n = 0) =>
  view.eval((n) => {
    const box = document.querySelectorAll('.md-article .md-code-block')[n];
    const pre = box.querySelector('pre');
    const top = document.querySelector('.md-view').getBoundingClientRect().top;
    const rect = (el) => {
      if (!el || !el.getClientRects().length) return null;
      const r = el.getBoundingClientRect();
      return { top: Math.round(r.top - top), bottom: Math.round(r.bottom - top), left: Math.round(r.left), right: Math.round(r.right) };
    };
    const wrap = box.querySelector('.md-wrap-button');
    return {
      block: rect(box),
      copy: rect(box.querySelector('.md-copy-button')),
      wrap: rect(wrap),
      pressed: wrap && wrap.getAttribute('aria-pressed'),
      overflow: pre.scrollWidth - pre.clientWidth,
      page: document.querySelector('.md-view').scrollWidth - document.querySelector('.md-view').clientWidth,
    };
  }, n);
/** The pointer comes into code block `n`: now it gets its wrap button, if it needs one. */
const enter = (view, n = 0) =>
  view.eval((n) => void document.querySelectorAll('.md-article .md-code-block pre')[n].dispatchEvent(new PointerEvent('pointerover', { bubbles: true })), n);
/** Scrolls the view so that `y` px of code block `n` are above it. */
async function scrollInto(view, y, n = 0) {
  for (let i = 0; i < 3; i++) {
    await view.eval((y, n) => {
      const v = document.querySelector('.md-view');
      v.scrollTop += document.querySelectorAll('.md-article .md-code-block')[n].getBoundingClientRect().top - v.getBoundingClientRect().top + y;
    }, i ? y : Math.min(y, 0), n);
    await view.settle(); // a large file gets its real heights now: first at the start of the block
  }
}
/** The text of the code line at the top of the view. */
const lineAtTop = (view) =>
  view.eval(() => {
    const code = document.querySelector('.md-code-block code').getBoundingClientRect();
    const top = document.querySelector('.md-view').getBoundingClientRect().top;
    const at = document.caretPositionFromPoint(Math.max(code.left, 0) + 2, top + 3);
    const range = document.createRange();
    range.setStart(document.querySelector('.md-code-block code'), 0);
    range.setEnd(at.offsetNode, at.offset);
    return range.toString().split('\n').length - 1;
  });

/** The top of character `k` of code line `line` (first code block), in px from the top of the view. */
const lineTop = (view, line, k = 0) =>
  view.eval((line, k) => {
    const code = document.querySelector('.md-article .md-code-block code');
    let at = code.textContent.split('\n').slice(0, line).join('\n').length + (line ? 1 : 0) + k;
    const nodes = document.createTreeWalker(code, NodeFilter.SHOW_TEXT);
    for (let node = nodes.nextNode(); node; at -= node.data.length, node = nodes.nextNode()) {
      if (at >= node.data.length) continue;
      const range = document.createRange();
      range.setStart(node, at);
      range.setEnd(node, at + 1);
      return [...range.getClientRects()].at(-1).top - document.querySelector('.md-view').getBoundingClientRect().top;
    }
  }, line, k);
const scrollBy = async (view, y) => {
  await view.eval((y) => void (document.querySelector('.md-view').scrollTop += y), y);
  await view.settle();
};
const toggleWrap = async (view, n = 0) => {
  await enter(view, n);
  await view.eval((n) => document.querySelectorAll('.md-article .md-code-block')[n].querySelector('.md-wrap-button').click(), n);
  await view.settle();
};
const pushText = async (view, host, from, to) => {
  assert.ok(host.text.includes(from));
  host.text = host.text.replace(from, to);
  host.version++;
  await view.push(host.update());
  await view.settle();
};
const wrapStates = (view) => view.eval(() => [...document.querySelectorAll('.md-article .md-code-block')].map((b) => b.classList.contains('md-code-wrap')));
const setZoom = async (view, steps) => {
  for (let i = 0; i < Math.abs(steps); i++) {
    await view.page.keyboard.down('Control');
    await view.page.keyboard.press(steps < 0 ? 'Minus' : 'Equal');
    await view.page.keyboard.up('Control');
  }
  await view.settle();
};
const near = (a, b, what) => assert.ok(Math.abs(a - b) <= 2, `${what}: ${a} against ${b}`);
/** Two code blocks in one top-level block. */
const LIST = (a, b) => `# List\n\n- one\n\n  \`\`\`js\n  ${a}\n  \`\`\`\n\n- two\n\n  \`\`\`js\n  ${b}\n  \`\`\`\n`;

H.suite('markdown code blocks: the buttons stay in reach, long lines wrap', ({ test }) => {
  for (const [name, text] of [['normal', DOC], ['large', LARGE]]) {
    test(`${name} file: Copy is at the top of the view inside a long block and never leaves the block`, async (h) => {
      await h.use(mdHost('code.md', text), {}, async (view) => {
        await view.page.waitForFunction(() => document.querySelector('.md-article .md-code-block'), { timeout: 30000, polling: 50 });
        assert.equal(await view.eval(() => document.querySelector('.md-article').classList.contains('md-large')), name === 'large');
        await scrollInto(view, -40);
        const start = await measure(view);
        assert.equal(start.copy.top - start.block.top, 7, 'at rest: at the top of the block');
        await scrollInto(view, 1500);
        const middle = await measure(view);
        assert.ok(middle.block.top < -1000 && middle.block.bottom > 1000, JSON.stringify(middle));
        assert.ok(middle.copy.top >= 0 && middle.copy.top <= 12, `at the top of the view: ${JSON.stringify(middle)}`);
        assert.equal(middle.copy.right, start.copy.right);
        const height = middle.block.bottom - middle.block.top;
        await scrollInto(view, height - 15);
        const end = await measure(view);
        assert.ok(end.copy.bottom <= end.block.bottom, `inside its block: ${JSON.stringify(end)}`);
        await scrollInto(view, 1500);
        await view.eval(() => {
          window.__clip = '';
          navigator.clipboard.writeText = async (t) => void (window.__clip = t);
        });
        await view.page.mouse.move(middle.block.left + 60, 300);
        await view.page.waitForFunction(() => getComputedStyle(document.querySelector('.md-copy-button')).opacity === '1', { timeout: 3000, polling: 50 });
        await view.page.click('.md-article .md-copy-button');
        assert.equal(await view.eval(() => window.__clip), CODE, 'the whole block');
      });
    });
  }

  test('one button wraps and unwraps the long lines; the copied text stays the same; nothing goes to the host', async (h) => {
    const host = mdHost('code.md', DOC);
    await h.use(host, {}, async (view) => {
      await enter(view, 1);
      assert.equal((await measure(view)).wrap, null, 'made only when it is needed: a large file has thousands of blocks');
      await view.page.hover('.md-article .md-code-block');
      const before = await measure(view);
      assert.ok(before.overflow > 100);
      assert.ok(before.wrap, 'the button is there');
      assert.equal(before.pressed, 'false');
      assert.equal((await measure(view, 1)).wrap, null, 'no button on a block without long lines');
      await view.clearPosted();
      await view.page.click('.md-article .md-wrap-button');
      const on = await measure(view);
      assert.deepEqual([on.pressed, on.overflow], ['true', 0]);
      assert.ok(on.block.bottom - on.block.top > before.block.bottom - before.block.top + 100, 'the lines take more rows');
      await view.eval(() => (navigator.clipboard.writeText = async (t) => void (window.__clip = t)));
      await view.page.click('.md-article .md-copy-button');
      assert.equal(await view.eval(() => window.__clip), CODE, 'no line breaks are added');
      await view.page.click('.md-article .md-wrap-button');
      const off = await measure(view);
      assert.deepEqual([off.pressed, off.overflow, off.block.bottom - off.block.top], ['false', before.overflow, before.block.bottom - before.block.top]);
      assert.deepEqual((await view.posted()).filter((m) => m.type !== 'log'), []);
      assert.deepEqual(host.edits, []);
    });
  });

  test('keyboard and screen reader: named buttons after the code, Space and Enter switch, the button keeps the focus', async (h) => {
    await h.use(mdHost('code.md', DOC), {}, async (view) => {
      const at = () => view.eval(() => { const e = document.activeElement; return [e.localName, e.getAttribute('aria-label'), e.getAttribute('aria-pressed')]; });
      await view.eval(() => document.querySelector('.md-view').focus());
      for (let i = 0; i < 4 && (await at())[1] !== 'Wrap long lines'; i++) await view.page.keyboard.press('Tab');
      assert.deepEqual(await at(), ['button', 'Wrap long lines', 'false']);
      await view.page.waitForFunction(() => getComputedStyle(document.activeElement).opacity === '1', { timeout: 3000, polling: 50 });
      assert.notEqual(await view.eval(() => getComputedStyle(document.activeElement).outlineStyle), 'none');
      await view.page.keyboard.press('Space');
      assert.deepEqual(await at(), ['button', 'Wrap long lines', 'true']);
      await view.page.keyboard.press('Enter');
      assert.deepEqual(await at(), ['button', 'Wrap long lines', 'false']);
      await view.page.keyboard.press('Tab');
      assert.deepEqual(await at(), ['button', 'Copy code', null]);
      assert.equal(await view.eval(() => document.querySelector('.md-article').innerText.includes('Wrap')), false, 'its name is not page text');
    });
  });

  for (const [name, text] of [['normal', DOC], ['large', LARGE]]) {
    test(`${name} file: a switch in the middle of a block keeps the line at the top of the view`, async (h) => {
      await h.use(mdHost('code.md', text), {}, async (view) => {
        await view.page.waitForFunction(() => document.querySelector('.md-article .md-code-block'), { timeout: 30000, polling: 50 });
        await scrollInto(view, 2003);
        await enter(view);
        const line = await lineAtTop(view);
        assert.ok(line > 50, `in the block: ${line}`);
        for (const pressed of ['true', 'false']) {
          await view.eval(() => document.querySelector('.md-wrap-button').click());
          await view.settle();
          await sleep(150);
          assert.equal((await measure(view)).pressed, pressed);
          assert.equal(await lineAtTop(view), line);
        }
      });
    });
  }

  test('a wrapped block stays wrapped when the file changes, also when its own code changes', async (h) => {
    const host = mdHost('code.md', DOC);
    await h.use(host, {}, async (view) => {
      await enter(view);
      await view.eval(() => document.querySelector('.md-wrap-button').click());
      for (const [from, to] of [['Before.', 'Before, changed.'], ['const line0 = 0;', 'const line0 = 1;'], ['Before, changed.\n', '```js\nnew block\n```\n']]) {
        host.text = host.text.replace(from, to);
        host.version++;
        await view.push(host.update());
        await view.settle();
        const states = await view.eval(() => [...document.querySelectorAll('.md-article .md-code-block')].map((b) => [b.querySelector('code').textContent.length > 100, String(b.querySelector('.md-wrap-button')?.getAttribute('aria-pressed') === 'true')]));
        for (const [long, pressed] of states) assert.equal(pressed, String(long), `after "${to}": ${JSON.stringify(states)}`);
      }
    });
  });

  test('a narrow panel: the button appears when the lines stop fitting, both buttons fit, the page does not scroll sideways', async (h) => {
    await h.use(mdHost('code.md', `# Code\n\n\`\`\`\n${'word '.repeat(14)}\n\`\`\`\n`), {}, async (view) => {
      await view.page.setViewport({ width: 1000, height: 600 });
      await view.settle();
      await enter(view);
      assert.equal((await measure(view)).wrap, null);
      await view.page.setViewport({ width: 320, height: 600 });
      await view.settle();
      await enter(view);
      const m = await measure(view);
      assert.ok(m.wrap && m.wrap.left >= m.block.left && m.wrap.right <= m.copy.left && m.copy.right <= m.block.right, JSON.stringify(m));
      assert.equal(m.page, 0);
      await view.eval(() => document.querySelector('.md-wrap-button').click());
      assert.deepEqual([(await measure(view)).overflow, (await measure(view)).page], [0, 0]);
      await view.eval(() => document.querySelector('.md-wrap-button').click());
      await view.page.setViewport({ width: 1000, height: 600 });
      await view.settle();
      await enter(view);
      assert.equal((await measure(view)).wrap, null, 'gone when the lines fit again');
    });
  });

  for (const [lang, steps] of [['js', 0], ['', 0], ['js', 5]]) {
    test(`unwrap with a later row of a long line at the top: the line stays in view, no drift (${lang || 'no language'}, zoom ${steps})`, async (h) => {
      await h.use(mdHost('code.md', DOC.replace('```js', `\`\`\`${lang}`)), {}, async (view) => {
        await setZoom(view, steps);
        await toggleWrap(view);
        for (const line of [23, 58, 103]) {
          const first = await lineTop(view, line);
          let k = 1;
          while ((await lineTop(view, line, k)) <= first + 2) k++; // the first character of the second row
          await scrollBy(view, (await lineTop(view, line, k)) + 3);
          await toggleWrap(view);
          near(await lineTop(view, line), -3, `line ${line} unwrapped`);
          await toggleWrap(view);
          near(await lineTop(view, line), -3, `line ${line} wrapped again`);
        }
      });
    });
  }

  for (const lang of ['', 'python']) {
    test(`a blank line at the top of the view stays there (${lang || 'no language'})`, async (h) => {
      const code = Array.from({ length: 60 }, (_, i) => `def f${i}(a):\n    return "${LONG.slice(5, 300)}"\n\n`).join('\n');
      await h.use(mdHost('code.md', `# Code\n\n\`\`\`${lang}\n${code}\n\`\`\`\n\n${'Text after.\n\n'.repeat(40)}`), {}, async (view) => {
        for (const line of [150, 151, 152, 153, 154]) {
          await scrollBy(view, await lineTop(view, line));
          const before = await lineTop(view, line);
          for (const state of ['wrapped', 'unwrapped']) {
            await toggleWrap(view);
            near(await lineTop(view, line), before, `line ${line} ${state}`);
          }
        }
      });
    });
  }

  test('two equal code blocks in one list: an update keeps the wrap state of each', async (h) => {
    const host = mdHost('code.md', LIST(LONG, LONG));
    await h.use(host, {}, async (view) => {
      await toggleWrap(view, 1);
      await pushText(view, host, '- one', '- one changed');
      assert.deepEqual(await wrapStates(view), [false, true]);
      await pushText(view, host, '- one changed', '- zero\n\n  ```js\n  new\n  ```\n\n- one');
      assert.deepEqual(await wrapStates(view), [false, false, true], 'a new block before them');
      await toggleWrap(view, 1);
      await pushText(view, host, '- zero', '- zero changed');
      assert.deepEqual(await wrapStates(view), [false, true, true], 'both wrapped');
    });
  });

  for (const name of ['Copy code', 'Wrap long lines']) {
    test(`an update keeps the focus on "${name}" of the same code block`, async (h) => {
      const host = mdHost('code.md', LIST(`A ${LONG}`, 'B short'));
      await h.use(host, {}, async (view) => {
        const at = () => view.eval(() => [document.activeElement.getAttribute('aria-label'), document.activeElement.closest('.md-code-block')?.querySelector('code').textContent.slice(0, 1)]);
        await view.eval(() => {
          window.__clip = [];
          navigator.clipboard.writeText = async (t) => void window.__clip.push(t.slice(0, 1));
          document.querySelector('.md-view').focus();
        });
        for (let i = 0; i < 8 && (await at())[0] !== name; i++) await view.page.keyboard.press('Tab');
        assert.deepEqual(await at(), [name, 'A']);
        await pushText(view, host, '- one', '- one changed');
        assert.deepEqual(await at(), [name, 'A']);
        await pushText(view, host, 'A x', 'A y'); // the code itself
        assert.deepEqual(await at(), [name, 'A']);
        await view.page.keyboard.press('Enter');
        await sleep(100);
        assert.deepEqual(await view.eval(() => window.__clip), name === 'Copy code' ? ['A'] : []);
        assert.deepEqual(await wrapStates(view), [name !== 'Copy code', false]);
      });
    });
  }

  test('Tab between the buttons does not move the text', async (h) => {
    await h.use(mdHost('code.md', DOC), {}, async (view) => {
      for (const steps of [0, 5, -10]) { // 100 %, 200 %, 50 %
        await setZoom(view, steps);
        await scrollInto(view, 1500);
        await enter(view);
        await view.eval(() => document.querySelector('.md-article .md-code-block pre').focus({ preventScroll: true }));
        const top = () => view.eval(() => document.querySelector('.md-view').scrollTop);
        const before = await top();
        for (const label of ['Wrap long lines', 'Copy code']) {
          await view.page.keyboard.press('Tab');
          assert.equal(await view.eval(() => document.activeElement.getAttribute('aria-label')), label);
          assert.equal(await top(), before);
        }
      }
    });
  });

  test('right-to-left text: Copy stays at the right edge', async (h) => {
    await h.use(mdHost('code.md', `<div dir="rtl">\n\n\`\`\`js\n${LONG}\n\`\`\`\n\n</div>\n`), {}, async (view) => {
      await enter(view);
      const m = await measure(view);
      assert.ok(m.wrap.right <= m.copy.left, JSON.stringify(m));
    });
  });

  test('the find bar does not cover the buttons', async (h) => {
    await h.use(mdHost('code.md', DOC), {}, async (view) => {
      for (const steps of [0, 5, -10]) { // 100 %, 200 %, 50 %
        await setZoom(view, steps);
        await scrollInto(view, 1500);
        await enter(view);
        await view.eval(() => document.querySelector('.md-find-btn').click());
        const bar = await view.eval(() => document.querySelector('.md-find').getBoundingClientRect().bottom - document.querySelector('.md-view').getBoundingClientRect().top);
        const open = await measure(view);
        assert.ok(bar > 20 && open.copy.top >= bar && open.wrap.top >= bar && open.copy.top <= bar + 20, JSON.stringify([steps, bar, open]));
        await view.page.keyboard.press('Escape');
        assert.ok((await measure(view)).copy.top <= 14);
      }
    });
  });

  test('a wrap button written in the document does nothing and does not look like ours', async (h) => {
    const text = `# Fake\n\n<div class="md-code-block"><div class="md-code-tools"><button class="md-wrap-button" type="button">x</button></div><pre><code>${LONG}</code></pre></div>\n`;
    await h.use(mdHost('fake.md', text), {}, async (view) => {
      const res = await view.eval(() => {
        const fake = [...document.querySelectorAll('.md-article button')].find((b) => b.textContent === 'x');
        document.querySelector('.md-article pre').dispatchEvent(new PointerEvent('pointerover', { bubbles: true }));
        if (fake) fake.click();
        return { look: !!fake && fake.classList.contains('md-wrap-button'), wrapped: !!document.querySelector('.md-article [aria-pressed="true"]') };
      });
      assert.deepEqual(res, { look: false, wrapped: false });
    });
  });

  for (const theme of ['light', 'dark', 'hc', 'hcl']) {
    test(`${theme}: the wrap button is opaque, and pressed looks different`, async (h) => {
      await h.use(mdHost('code.md', DOC), { theme }, async (view) => {
        if (theme === 'dark') await view.eval(() => document.documentElement.style.setProperty('--vscode-inputOption-activeBorder', 'rgba(0, 0, 0, 0)')); // Dark 2026
        await enter(view);
        const look = () => view.eval(() => { const c = getComputedStyle(document.querySelector('.md-wrap-button')); return { bg: c.backgroundColor, rest: [c.backgroundImage, c.borderColor, c.outline].join() }; });
        const off = await look();
        assert.doesNotMatch(off.bg, /rgba\(.*, 0(\.\d+)?\)|transparent/);
        await view.eval(() => document.querySelector('.md-wrap-button').click());
        const on = await look();
        assert.equal(on.bg, off.bg);
        assert.notEqual(on.rest, off.rest);
        const edge = () => view.eval(() => {
          const button = document.querySelector('.md-wrap-button');
          button.focus();
          const c = getComputedStyle(button);
          return { focus: button.matches(':focus-visible'), color: c.borderTopColor, width: parseFloat(c.borderTopWidth) };
        });
        await view.page.keyboard.press('Shift');
        const pressed = await edge();
        assert.ok(pressed.focus);
        assert.doesNotMatch(pressed.color, /rgba\(.*, 0(\.\d+)?\)|transparent/, 'a visible edge, also in a theme without inputOption.activeBorder');
        assert.equal(pressed.width, theme.startsWith('hc') ? 3 : 1, 'high contrast: a thick edge, also with the focus');
      });
    });
  }
});

/** A PNG of one colour. */
function png(width, height) {
  const crc = (buf) => { let c = ~0; for (const b of buf) { c ^= b; for (let k = 0; k < 8; k++) c = (c >>> 1) ^ (c & 1 ? 0xedb88320 : 0); } return ~c >>> 0; };
  const chunk = (type, data) => { const body = Buffer.concat([Buffer.from(type), data]); const out = Buffer.alloc(body.length + 8); out.writeUInt32BE(data.length); body.copy(out, 4); out.writeUInt32BE(crc(body), body.length + 4); return out; };
  const head = Buffer.alloc(13);
  head.writeUInt32BE(width); head.writeUInt32BE(height, 4); head[8] = 8; head[9] = 0;
  const rows = Buffer.alloc((width + 1) * height, 120);
  for (let y = 0; y < height; y++) rows[y * (width + 1)] = 0;
  return Buffer.concat([Buffer.from([137, 80, 78, 71, 13, 10, 26, 10]), chunk('IHDR', head), chunk('IDAT', zlib.deflateSync(rows)), chunk('IEND', Buffer.alloc(0))]);
}
const BIG = `data:image/png;base64,${png(2400, 1200).toString('base64')}`;
const TALL = `data:image/png;base64,${png(300, 20000).toString('base64')}`;
const SVG = `data:image/svg+xml,${encodeURIComponent('<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 40 20"><script>parent.hacked=1</script><rect width="40" height="20" fill="red"/></svg>')}`;
const IMAGES = `# Images

A small ![Small](images/sample.png) one.

![Big](${BIG})

[![Linked](images/sample.png)](https://example.com/page)

![Tall](${TALL})

<img alt="Vector" src="${SVG.replace(/'/g, '%27')}">

<img alt="&lt;img src=x onerror=hacked=1&gt;" src="images/sample.png">

![Gone](images/gone.png)
`;
const OPTS = { ignoreErrors: /404|ERR_/ };
const openMenu = (view, alt) =>
  view.eval((alt) => {
    const img = document.querySelector(`.md-article img[alt="${CSS.escape(alt)}"]`);
    img.dispatchEvent(new MouseEvent('contextmenu', { bubbles: true, cancelable: true, clientX: 50, clientY: 50 }));
    return [...document.querySelectorAll('.fv-menu [role="menuitem"]')].map((i) => i.textContent);
  }, alt);
async function openFull(view, alt) {
  await openMenu(view, alt);
  await view.eval(() => [...document.querySelectorAll('.fv-menu [role="menuitem"]')].find((i) => i.textContent === 'Open full screen').click());
  await view.page.waitForFunction(() => { const i = document.querySelector('.md-diagram-stage > img'); return !i || i.complete; }, { timeout: 5000, polling: 20 });
}
/** Page code: the full-screen view. */
const full = (view) =>
  view.eval(() => {
    const d = document.querySelector('.md-diagram-full');
    if (!d) return null;
    const img = d.querySelector('.md-diagram-stage > img');
    const r = img.getBoundingClientRect();
    return {
      role: d.getAttribute('role'), modal: d.getAttribute('aria-modal'), name: d.getAttribute('aria-label'), alt: img.getAttribute('alt'),
      tools: [...d.querySelectorAll('.md-diagram-btn')].map((b) => b.getAttribute('aria-label')),
      hint: d.querySelector('[role="toolbar"]').getAttribute('aria-label') + d.querySelector('.md-diagram-stage').getAttribute('aria-description'),
      focus: document.activeElement === d.querySelector('.md-diagram-stage'), inert: document.querySelector('.md-body').inert,
      left: r.left, top: r.top, width: Math.round(r.width), height: Math.round(r.height), right: r.right, bottom: r.bottom,
      natural: img.naturalWidth, w: window.innerWidth, h: window.innerHeight,
    };
  });

H.suite('markdown images: full screen', ({ test }) => {
  test('from the image menu: a dialog with the image fitted to it; zoom, pan, fit, Escape', async (h) => {
    const host = mdHost('pics.md', IMAGES);
    await h.use(host, OPTS, async (view) => {
      assert.deepEqual(await openMenu(view, 'Big'), ['Copy image', 'Open full screen']);
      assert.deepEqual(await openMenu(view, 'Small'), ['Copy image', 'Open image', 'Open full screen']);
      await openFull(view, 'Big');
      const v = await full(view);
      assert.deepEqual({ role: v.role, modal: v.modal, name: v.name, alt: v.alt, focus: v.focus, inert: v.inert }, { role: 'dialog', modal: 'true', name: 'Image, full screen', alt: 'Big', focus: true, inert: true });
      assert.deepEqual(v.tools, ['Zoom in', 'Zoom out', 'Fit to screen', 'Close full screen']);
      assert.doesNotMatch(v.hint, /diagram/i);
      assert.ok(v.left >= 0 && v.top >= 0 && v.right <= v.w && v.bottom <= v.h, JSON.stringify(v));
      assert.ok(Math.abs(v.width / v.height - 2) < 0.02, 'its shape');
      assert.ok(v.width > v.w * 0.9 || v.height > v.h * 0.8, 'as large as the panel allows');
      await view.page.keyboard.press('+');
      const zoomed = await full(view);
      assert.ok(Math.abs(zoomed.width / v.width - 1.25) < 0.01);
      await view.page.keyboard.press('+');
      await view.page.keyboard.press('ArrowRight');
      const panned = await full(view);
      await view.page.keyboard.press('ArrowRight');
      assert.equal(Math.round((await full(view)).left - panned.left), -40);
      const from = await full(view);
      await view.page.mouse.move(400, 300);
      await view.page.mouse.down();
      await view.page.mouse.move(430, 310, { steps: 4 });
      await view.page.mouse.up();
      assert.equal(Math.round((await full(view)).left - from.left), 30, 'a drag moves it (the browser does not start its own image drag)');
      await view.page.keyboard.down('Control');
      await view.page.mouse.wheel({ deltaY: -100 });
      await view.page.keyboard.up('Control');
      await view.settle();
      assert.ok((await full(view)).width > from.width);
      await view.page.keyboard.press('0');
      assert.equal((await full(view)).width, v.width);
      await view.page.click('.md-diagram-full .md-diagram-btn[data-act="zoomIn"]');
      assert.ok((await full(view)).width > v.width);
      await view.page.keyboard.press('Escape');
      assert.equal(await full(view), null);
      assert.deepEqual(await view.eval(() => [document.activeElement.getAttribute('alt'), document.querySelector('.md-body').inert]), ['Big', false]);
      assert.deepEqual((await view.posted()).filter((m) => !['ready', 'log', 'setMode'].includes(m.type)), []);
      assert.deepEqual(host.edits, []);
    });
  });

  test('keyboard only: the menu of an image and of a linked image; a click on a linked image still follows its link', async (h) => {
    await h.use(mdHost('pics.md', IMAGES), OPTS, async (view) => {
      await view.eval(() => document.querySelector('img[alt="Small"]').focus());
      await view.page.keyboard.press('Enter');
      await view.page.keyboard.press('End');
      await view.page.keyboard.press('Enter');
      const v = await full(view);
      assert.equal(v.focus, true);
      assert.equal(v.width, v.natural, 'a small image keeps its size');
      assert.ok(Math.abs((v.left + v.right) / 2 - v.w / 2) < 2, 'in the middle');
      const stops = [];
      for (let i = 0; i < 2; i++) {
        await view.page.keyboard.press('Tab');
        stops.push(await view.eval(() => document.activeElement.getAttribute('aria-label')));
      }
      assert.deepEqual(stops, ['Zoom in', 'Image'], 'Tab stays inside');
      await view.page.keyboard.press('Escape');
      assert.equal(await view.eval(() => document.activeElement.getAttribute('alt')), 'Small');
      await view.page.click('img[alt="Linked"]');
      assert.deepEqual((await view.posted('openLink')).map((m) => m.href), ['https://example.com/page']);
      assert.equal(await full(view), null);
      await openFull(view, 'Linked');
      assert.equal((await full(view)).alt, 'Linked');
      await view.page.keyboard.press('Escape');
      assert.equal(await view.eval(() => document.activeElement.localName), 'a', 'the focus is back on the link');
      assert.equal((await view.posted('openLink')).length, 1);
    });
  });

  test('a very tall image can be zoomed to its own size; a vector image without a size is shown', async (h) => {
    await h.use(mdHost('pics.md', IMAGES), OPTS, async (view) => {
      await openFull(view, 'Tall');
      const fit = await full(view);
      assert.ok(fit.bottom <= fit.h && fit.width < 30, JSON.stringify(fit));
      for (let i = 0; i < 30; i++) await view.page.keyboard.press('+');
      assert.ok((await full(view)).width >= 299, `readable: ${(await full(view)).width}`);
      assert.equal(await view.eval(() => document.querySelector('.md-diagram-full [data-act="zoomIn"]').getAttribute('aria-disabled')), 'true');
      await view.page.keyboard.press('Escape');
      await openFull(view, 'Vector');
      const v = await full(view);
      assert.ok(v.width > 100 && Math.abs(v.width / v.height - 2) < 0.05, JSON.stringify(v));
    });
  });

  test('hostile and missing images: text stays text, no menu on a missing image, one that fails later closes the view with a message', async (h) => {
    await h.use(mdHost('pics.md', IMAGES), OPTS, async (view) => {
      await openFull(view, '<img src=x onerror=hacked=1>');
      assert.equal((await full(view)).alt, '<img src=x onerror=hacked=1>');
      assert.equal(await view.eval(() => document.querySelectorAll('.md-diagram-full img').length), 1);
      await view.page.keyboard.press('Escape');
      assert.deepEqual(await openMenu(view, 'Gone'), []);
      await openMenu(view, 'Small');
      await view.eval(() => {
        Object.defineProperty(document.querySelector('img[alt="Small"]'), 'currentSrc', { value: '/res/images/deleted.png' }); // deleted after it was shown
        [...document.querySelectorAll('.fv-menu [role="menuitem"]')].at(-1).click();
      });
      await view.page.waitForFunction(() => !document.querySelector('.md-diagram-full'), { timeout: 5000, polling: 50 });
      assert.match(await view.eval(() => document.querySelector('.md-status').textContent), /The image could not be shown\./);
      assert.equal(await view.eval(() => document.activeElement.getAttribute('alt')), 'Small');
      assert.equal(await view.eval(() => window.hacked), undefined);
    });
  });

  test('a right click in the open view: no menu of VS Code (it has nothing for an image), the keys still work', async (h) => {
    await h.use(mdHost('pics.md', IMAGES), OPTS, async (view) => {
      await openFull(view, 'Big');
      const before = await full(view);
      const shown = await view.eval(() => document.querySelector('.md-diagram-full img').dispatchEvent(new MouseEvent('contextmenu', { bubbles: true, cancelable: true })));
      assert.equal(shown, false);
      await view.page.keyboard.press('+');
      assert.ok((await full(view)).width > before.width);
    });
  });

  test('an update of the file behind the open view: the view stays, Escape works', async (h) => {
    const host = mdHost('pics.md', IMAGES);
    await h.use(host, OPTS, async (view) => {
      await openFull(view, 'Small');
      host.text = host.text.replace('A small', 'Another small');
      host.version++;
      await view.push(host.update());
      await view.settle();
      assert.equal((await full(view)).alt, 'Small');
      await view.page.keyboard.press('Escape');
      assert.deepEqual(await view.eval(() => [!!document.querySelector('.md-diagram-full'), document.activeElement.classList.contains('md-view'), document.querySelector('.md-body').inert]), [false, true, false]);
    });
  });
});
