// Markdown Preview (0.2.2): image copy / open (M4), diagram height (M5), a diagram in its own tab (M6).
'use strict';
const assert = require('node:assert/strict');
const H = require('./harness');
const { mdHost } = require('./md-host');

const sleep = (ms) => new Promise((r) => setTimeout(r, ms));
const DATA = 'data:image/png;base64,' + require('node:fs').readFileSync(require('node:path').join(H.SAMPLES, 'images', 'sample.png')).toString('base64');
const IMAGE_DOC = `# Images

A picture ![Local](images/sample.png) in the text.

[![Linked](images/sample.png)](https://example.com/page)

![Embedded](${DATA})

<img alt="Remote" src="https://remote.invalid/r.png">
`;

/** Page code: keeps every clipboard write (texts; pictures as { type, width, height }). */
function recordClipboard() {
  window.__clip = [];
  navigator.clipboard.writeText = async (t) => void window.__clip.push(['text', t]);
  navigator.clipboard.write = async (items) => {
    const blob = await items[0].getType('image/png');
    const bmp = await createImageBitmap(blob);
    window.__clip.push(['image', items[0].types.join(), bmp.width, bmp.height]);
  };
}
/** remote.invalid serves the picture, but does not allow to read it (no CORS header): it is shown and cannot be copied. */
async function serveRemote(page) {
  await page.setRequestInterception(true);
  page.on('request', (request) =>
    /remote\.invalid/.test(request.url()) ? request.respond({ status: 200, contentType: 'image/png', body: Buffer.from(DATA.split(',')[1], 'base64') }) : request.continue(),
  );
}
const imageDoc = (h, opts, fn) =>
  h.use(mdHost('pics.md', IMAGE_DOC), { ignoreErrors: /remote\.invalid|ERR_/, before: serveRemote, ...opts }, async (view) => {
    await view.settle();
    await view.eval(recordClipboard);
    await fn(view);
  });
const menu = (view) =>
  view.eval(() => {
    const m = document.querySelector('.fv-menu');
    return m && { label: m.getAttribute('aria-label'), items: [...m.querySelectorAll('[role="menuitem"]')].map((i) => i.textContent), focus: m.contains(document.activeElement) };
  });
const clip = async (view) => {
  await view.page.waitForFunction(() => window.__clip.length > 0, { timeout: 10000, polling: 50 });
  return view.eval(() => window.__clip.splice(0));
};
const pick = (view, label) => view.eval((l) => [...document.querySelectorAll('.fv-menu [role="menuitem"]')].find((i) => i.textContent === l).click(), label);

H.suite('markdown images: copy and open (M4)', ({ test }) => {
  test('right click on an image: copy it as a picture, open its file through the host', async (h) => {
    await imageDoc(h, {}, async (view) => {
      await view.page.click('img[alt="Local"]', { button: 'right' });
      assert.deepEqual(await menu(view), { label: 'Image menu', items: ['Copy image', 'Open image', 'Open full screen'], focus: true });
      await view.page.click('.fv-menu [role="menuitem"]');
      assert.deepEqual(await clip(view), [['image', 'image/png', 64, 64]]);
      await view.page.waitForFunction(() => document.querySelector('.md-status').textContent === 'Image copied.', { timeout: 3000, polling: 50 });
      assert.equal(await menu(view), null, 'the menu closed');
      await view.page.click('img[alt="Local"]', { button: 'right' });
      await pick(view, 'Open image');
      assert.deepEqual(await view.posted('openLink'), [{ type: 'openLink', href: 'images/sample.png' }], 'the path as written, for the link policy of the host');
      assert.deepEqual(view.host.edits, []);
    });
  });

  test('keyboard: the image is a tab stop; Enter and Shift+F10 open the menu, arrows move, Escape goes back', async (h) => {
    await imageDoc(h, {}, async (view) => {
      await view.eval(() => document.querySelector('.md-view').focus());
      await view.page.keyboard.press('Tab');
      const at = () => view.eval(() => document.activeElement.getAttribute('alt') || document.activeElement.textContent);
      assert.equal(await at(), 'Local');
      assert.notEqual(await view.eval(() => getComputedStyle(document.activeElement).outlineStyle), 'none', 'the focus is visible');
      await view.page.keyboard.press('Enter');
      assert.ok((await menu(view)).focus);
      await view.page.keyboard.press('ArrowDown');
      assert.equal(await at(), 'Open image');
      await view.page.keyboard.press('Escape');
      assert.equal(await menu(view), null);
      assert.equal(await at(), 'Local', 'the focus is back on the image');
      await view.page.keyboard.down('Shift');
      await view.page.keyboard.press('F10');
      await view.page.keyboard.up('Shift');
      assert.ok((await menu(view)).focus);
      await view.page.keyboard.press('Enter');
      assert.equal((await clip(view))[0][0], 'image');
      assert.equal(await at(), 'Local');
      // An image in a link adds no second tab stop: the menu opens from the link; Enter still follows the link.
      await view.page.keyboard.press('Tab');
      assert.equal(await view.eval(() => document.activeElement.localName), 'a');
      await view.page.keyboard.down('Shift');
      await view.page.keyboard.press('F10');
      await view.page.keyboard.up('Shift');
      await pick(view, 'Open image');
      await view.page.keyboard.press('Enter');
      assert.deepEqual((await view.posted('openLink')).map((m) => m.href), ['images/sample.png', 'https://example.com/page']);
      assert.equal(await view.eval(() => document.querySelector('a > img').hasAttribute('tabindex')), false);
    });
  });

  test('an embedded image is copied but has no file to open; a remote one opens in the browser and, when its server refuses, its address is copied', async (h) => {
    await imageDoc(h, {}, async (view) => {
      await view.page.click('img[alt="Embedded"]', { button: 'right' });
      assert.deepEqual((await menu(view)).items, ['Copy image', 'Open full screen']);
      await pick(view, 'Copy image');
      assert.deepEqual(await clip(view), [['image', 'image/png', 64, 64]]);
      const remote = () => view.eval(() => document.querySelector('img[alt="Remote"]').dispatchEvent(new MouseEvent('contextmenu', { bubbles: true, cancelable: true, clientX: 50, clientY: 50 })));
      await remote();
      assert.deepEqual((await menu(view)).items, ['Copy image', 'Open image in browser', 'Open full screen']);
      await pick(view, 'Copy image');
      assert.deepEqual(await clip(view), [['text', 'https://remote.invalid/r.png']]);
      await view.page.waitForFunction(() => /address was copied/.test(document.querySelector('.md-status').textContent), { timeout: 3000, polling: 50 });
      await remote();
      await pick(view, 'Open image in browser');
      assert.deepEqual((await view.posted('openLink')).map((m) => m.href), ['https://remote.invalid/r.png']);
      assert.deepEqual((await view.posted()).filter((m) => !['ready', 'openLink', 'log', 'setMode'].includes(m.type)), [], 'nothing else is asked of the host');
    });
  });

  test('outside an image the menu of VS Code stays; a click elsewhere closes ours', async (h) => {
    await imageDoc(h, {}, async (view) => {
      const prevented = await view.eval(() => !document.querySelector('.md-article h1').dispatchEvent(new MouseEvent('contextmenu', { bubbles: true, cancelable: true })));
      assert.equal(prevented, false);
      assert.equal(await menu(view), null);
      await view.page.click('img[alt="Local"]', { button: 'right' });
      assert.ok(await menu(view));
      await view.page.click('.md-article h1');
      assert.equal(await menu(view), null);
    });
  });
});

const GRAPH = 'flowchart LR\n  A[Start] --> B[End]\n';
const diagramDoc = (graph = GRAPH, before = 'Text before.') => `# Diagram\n\n${before}\n\n\`\`\`mermaid\n${graph}\`\`\`\n\nText after.\n`;
const waitDiagram = (view, text = 'Start') =>
  view.page.waitForFunction((t) => [...document.querySelectorAll('.md-article .mermaid > svg')].some((s) => s.textContent.includes(t)), { timeout: 30000, polling: 50 }, text);
const box = (view) =>
  view.eval(() => {
    const m = document.querySelector('.md-article .mermaid');
    const svg = m.querySelector(':scope > svg');
    const r = m.getBoundingClientRect();
    return { height: Math.round(r.height), svg: svg && Math.round(svg.getBoundingClientRect().height), bottom: r.bottom, x: r.left + r.width / 2 };
  });
async function dragHeight(view, dy) {
  const b = await box(view);
  await view.page.mouse.move(b.x, b.bottom - 3);
  await view.page.mouse.down();
  await view.page.mouse.move(b.x, b.bottom - 3 + dy, { steps: 4 });
  await view.page.mouse.up();
}
const setText = async (view, text) => {
  view.host.text = text;
  view.host.version++;
  await view.push(view.host.update());
};

H.suite('markdown diagram height (M5)', ({ test }) => {
  test('dragging the bottom edge changes the height, the diagram follows, the text moves, the file does not change', async (h) => {
    await h.use(mdHost('diagram.md', diagramDoc()), {}, async (view) => {
      await waitDiagram(view);
      await view.settle();
      const a = await box(view);
      await dragHeight(view, 150);
      const b = await box(view);
      assert.ok(Math.abs(b.height - a.height - 150) <= 1, `${a.height} -> ${b.height}`);
      assert.equal(b.svg, b.height, 'the picture fills the new box');
      await dragHeight(view, -2000);
      assert.equal((await box(view)).height, 42, 'never smaller than the toolbar with its margins');
      assert.equal(await view.eval(() => document.querySelector('.md-article .mermaid').classList.contains('md-diagram-moved')), false, 'the drag did not move the picture');
      assert.deepEqual(view.host.edits, []);
      assert.deepEqual((await view.posted()).filter((m) => m.type === 'edit' || m.type === 'openLink'), []);
    });
  });

  test('keyboard: the edge is a labelled separator; the arrow keys change the height', async (h) => {
    await h.use(mdHost('diagram.md', diagramDoc()), {}, async (view) => {
      await waitDiagram(view);
      await view.settle();
      const a = await box(view);
      const handle = () =>
        view.eval(() => {
          const e = document.querySelector('.md-diagram-resize');
          return { role: e.getAttribute('role'), label: e.getAttribute('aria-label'), o: e.getAttribute('aria-orientation'), now: Number(e.getAttribute('aria-valuenow')), tab: e.tabIndex };
        });
      assert.deepEqual(await handle(), { role: 'separator', label: 'Diagram height', o: 'horizontal', now: a.height, tab: 0 });
      await view.eval(() => document.querySelector('.md-diagram-resize').focus());
      await view.page.keyboard.press('ArrowDown');
      await view.page.keyboard.press('ArrowDown');
      await view.page.keyboard.press('ArrowUp');
      await view.settle();
      assert.equal((await box(view)).height, a.height + 20);
      assert.equal((await handle()).now, a.height + 20);
      assert.deepEqual(view.host.edits, []);
    });
  });

  test('the height stays when the text around the diagram, or the diagram itself, is edited (also through a syntax error)', async (h) => {
    await h.use(mdHost('diagram.md', diagramDoc()), {}, async (view) => {
      await waitDiagram(view);
      await view.settle();
      const natural = (await box(view)).height;
      await dragHeight(view, 120);
      const { height } = await box(view);
      assert.ok(Math.abs(height - natural - 120) <= 1);
      await setText(view, diagramDoc(GRAPH, 'Other text\n\nwith a new line.'));
      await view.settle();
      assert.equal((await box(view)).height, height, 'an edit above');
      await setText(view, diagramDoc('flowchart LR\n  A[Changed] --> B[End]\n'));
      await waitDiagram(view, 'Changed');
      await view.settle();
      assert.equal((await box(view)).height, height, 'an edit in the diagram');
      await setText(view, diagramDoc('flowchart LR\n  A[Chan --> \n'));
      await view.page.waitForFunction(() => document.querySelector('.md-article .md-mermaid-error'), { timeout: 10000, polling: 50 });
      await setText(view, diagramDoc('flowchart LR\n  A[Again] --> B[End]\n'));
      await waitDiagram(view, 'Again');
      await view.settle();
      assert.equal((await box(view)).height, height, 'after a syntax error');
    });
  });

  test('a theme change keeps the height; another diagram keeps its own', async (h) => {
    const two = diagramDoc() + '\n```mermaid\nflowchart LR\n  C[Second] --> D\n```\n';
    await h.use(mdHost('two.md', two), {}, async (view) => {
      await waitDiagram(view, 'Second');
      await view.settle();
      const second = () => view.eval(() => document.querySelectorAll('.md-article .mermaid')[1].offsetHeight);
      const natural = await second();
      const first = (await box(view)).height;
      await dragHeight(view, 90);
      const { height } = await box(view);
      assert.ok(Math.abs(height - first - 90) <= 1);
      await view.eval(() => document.documentElement.style.setProperty('--vscode-editor-background', '#102030'));
      await sleep(1500);
      await view.settle();
      assert.equal((await box(view)).height, height);
      assert.equal(await second(), natural);
    });
  });

  test('a zoomed diagram: the edge resizes and does not pan', async (h) => {
    await h.use(mdHost('diagram.md', diagramDoc()), {}, async (view) => {
      await waitDiagram(view);
      await view.settle();
      await view.eval(() => document.querySelector('.md-diagram-btn[data-act="zoomIn"]').click());
      const a = await box(view);
      await dragHeight(view, 60);
      assert.ok(Math.abs((await box(view)).height - a.height - 60) <= 1);
      assert.match(await view.eval(() => document.querySelector('.md-article .mermaid > svg').style.transform), /scale\(1\.25\)/);
    });
  });
});

/** A host like the diagram tab of the extension: 'ready' is answered with the diagram. */
function tabHost(source = GRAPH) {
  const host = mdHost('notes.md', '');
  const base = host.receive.bind(host);
  host.receive = async (msg) => (msg.type === 'ready' ? [{ type: 'diagram', fileName: 'notes.md', index: 3, source }] : base(msg));
  return host;
}
const waitStage = (view, text = 'Start') =>
  view.page.waitForFunction((t) => document.querySelector('.md-diagram-stage > svg')?.textContent.includes(t), { timeout: 30000, polling: 50 }, text);

H.suite('markdown diagram in its own tab (M6)', ({ test }) => {
  test('the toolbar button sends the number and the source of the diagram', async (h) => {
    const two = diagramDoc() + '\n```mermaid\nflowchart LR\n  C[Second] --> D\n```\n';
    await h.use(mdHost('two.md', two), {}, async (view) => {
      await waitDiagram(view, 'Second');
      assert.equal(await view.eval(() => document.querySelector('.md-diagram-btn[data-act="openTab"]').getAttribute('aria-label')), 'Open in a new tab');
      await view.eval(() => document.querySelectorAll('.md-diagram-btn[data-act="openTab"]')[1].click());
      assert.deepEqual(await view.posted('openDiagram'), [{ type: 'openDiagram', index: 2, source: 'flowchart LR\n  C[Second] --> D\n' }]);
    });
  });

  for (const theme of ['light', 'dark', 'hc']) {
    test(`${theme}: the tab shows the diagram over the whole panel with zoom, pan and keyboard`, async (h) => {
      await h.use(tabHost(), { theme }, async (view) => {
        await waitStage(view);
        await view.settle();
        const s = await view.eval(() => {
          const full = document.querySelector('.md-diagram-full');
          const svg = full.querySelector('.md-diagram-stage > svg').getBoundingClientRect();
          return {
            role: full.getAttribute('role'),
            label: full.getAttribute('aria-label'),
            fill: svg.width / innerWidth > 0.9,
            focus: document.activeElement.className,
            tools: [...full.querySelectorAll('.md-diagram-btn')].map((b) => b.dataset.act),
            opacity: getComputedStyle(full.querySelector('.md-diagram-tools')).opacity,
          };
        });
        assert.deepEqual(s, { role: 'region', label: 'Diagram 3 of notes.md', fill: true, focus: 'md-diagram-stage', tools: ['zoomIn', 'zoomOut', 'fit', 'copy', 'saveSvg', 'savePng'], opacity: '1' });
        const transform = () => view.eval(() => document.querySelector('.md-diagram-stage > svg').style.transform);
        await view.page.keyboard.press('+');
        await view.page.keyboard.press('+');
        const zoomed = await transform();
        assert.match(zoomed, /scale\(1\.5625\)/);
        await view.page.mouse.move(600, 400);
        await view.page.mouse.down();
        await view.page.mouse.move(540, 380, { steps: 4 });
        await view.page.mouse.up();
        assert.notEqual(await transform(), zoomed, 'a drag moves it');
        await view.page.keyboard.press('Escape');
        assert.ok(await view.eval(() => !!document.querySelector('.md-diagram-full')), 'Escape does not close the view of a tab');
        await view.page.click('.md-diagram-btn[data-act="saveSvg"]');
        const saved = await view.posted('saveDiagram');
        assert.equal(saved[0].name, 'notes-diagram-3');
      });
    });
  }

  test('a theme change draws it again with the same zoom; a new source replaces it', async (h) => {
    await h.use(tabHost(), {}, async (view) => {
      await waitStage(view);
      await view.page.keyboard.press('+');
      const id = await view.eval(() => document.querySelector('.md-diagram-stage > svg').id);
      await view.eval(() => document.documentElement.style.setProperty('--vscode-editor-background', '#102030'));
      await view.page.waitForFunction((old) => document.querySelector('.md-diagram-stage > svg').id !== old, { timeout: 10000, polling: 50 }, id);
      assert.match(await view.eval(() => document.querySelector('.md-diagram-stage > svg').style.transform), /scale\(1\.25\)/);
      await view.push({ type: 'diagram', fileName: 'notes.md', index: 3, source: 'flowchart LR\n  N[New one] --> B\n' });
      await waitStage(view, 'New one');
      assert.equal(await view.eval(() => document.querySelectorAll('.md-diagram-full').length), 1);
    });
  });

  test('a link in the diagram goes to the host (tab and full screen); a broken source says so', async (h) => {
    const LINKED = 'flowchart LR\n  A[Start] --> B[End]\n  click A href "https://example.com/a"\n';
    const clickLink = (view, sel) =>
      view.eval((s) => document.querySelector(`${s} a`).dispatchEvent(new MouseEvent('click', { bubbles: true, cancelable: true })), sel);
    await h.use(tabHost(LINKED), {}, async (view) => {
      await waitStage(view);
      assert.equal(await clickLink(view, '.md-diagram-stage'), false, 'the page does not navigate');
      assert.deepEqual((await view.posted('openLink')).map((m) => m.href), ['https://example.com/a']);
    });
    await h.use(mdHost('linked.md', diagramDoc(LINKED)), {}, async (view) => {
      await waitDiagram(view);
      await view.eval(() => document.querySelector('.md-diagram-btn[data-act="full"]').click());
      assert.equal(await clickLink(view, '.md-diagram-stage'), false);
      assert.deepEqual((await view.posted('openLink')).map((m) => m.href), ['https://example.com/a']);
    });
    await h.use(tabHost('flowchart LR\n  A[Sta -->\n'), { allowErrors: true }, async (view) => {
      await view.page.waitForFunction(() => /could not be drawn/.test(document.body.textContent), { timeout: 30000, polling: 50 });
    });
  });
});

const LINKS = 'flowchart LR\n  A[Start] --> B[End]\n  click A "https://example.com/a"\n  click B "#target"\n';
const LINKS_DOC = diagramDoc(LINKS) + '\nfiller\n'.repeat(60) + '\n## Target\n\nEnd.\n' + '\nfiller\n'.repeat(60);
const linkCentre = (view, scope, n = 0) =>
  view.eval(
    (s, i) => {
      const a = document.querySelectorAll(`${s} a`)[i];
      const r = a.getBoundingClientRect();
      const at = { x: r.left + r.width / 2, y: r.top + r.height / 2 };
      return { ...at, hit: a.contains(document.elementFromPoint(at.x, at.y)) };
    },
    scope,
    n,
  );
async function clickLink(view, scope, n = 0) {
  const at = await linkCentre(view, scope, n);
  assert.ok(at.hit, 'the link is under the pointer');
  await view.page.mouse.click(at.x, at.y);
}
const press = (view, act, scope = '.md-article') => view.eval((s) => document.querySelector(s).click(), `${scope} .md-diagram-btn[data-act="${act}"]`);
const hrefs = async (view) => (await view.posted('openLink')).map((m) => m.href);
/** The focused control, as a word. */
const focused = (view) =>
  view.eval(() => {
    const e = document.activeElement;
    return e.dataset.act || (e.closest('a') ? 'link ' + e.textContent.trim() : e.classList[0] || e.localName);
  });

H.suite('markdown media: fixes after the review', ({ test }) => {
  test('full screen: Tab and Shift+Tab reach the links of the diagram, also in a zoomed diagram', async (h) => {
    await h.use(mdHost('linked.md', LINKS_DOC), {}, async (view) => {
      await waitDiagram(view);
      await press(view, 'full');
      const tab = async () => (await view.page.keyboard.press('Tab'), focused(view));
      const seen = [await focused(view)];
      for (let i = 0; i < 4; i++) seen.push(await tab());
      assert.deepEqual(seen, ['md-diagram-stage', 'link Start', 'link End', 'zoomIn', 'md-diagram-stage']);
      await view.page.keyboard.down('Shift');
      assert.equal(await tab(), 'zoomIn');
      assert.equal(await tab(), 'link End');
      await view.page.keyboard.up('Shift');
      await press(view, 'zoomIn', '.md-diagram-full');
      for (let i = 0; i < 5; i++) await press(view, 'zoomIn', '.md-diagram-full');
      for (const name of ['zoomIn', 'md-diagram-stage', 'link Start', 'link End']) {
        assert.equal(await tab(), name);
        if (!name.startsWith('link')) continue;
        assert.ok((await linkCentre(view, '.md-diagram-stage', name === 'link End' ? 1 : 0)).hit, `${name} is moved into view`);
      }
      await view.page.keyboard.press('Shift');
      await view.eval(() => document.querySelector('.md-diagram-stage a').focus());
      await view.page.keyboard.press('Enter');
      assert.deepEqual(await hrefs(view), ['https://example.com/a']);
    });
  });

  test('a #heading link: full screen closes and the Preview shows the heading; the diagram tab says it works in the Preview only', async (h) => {
    await h.use(mdHost('linked.md', LINKS_DOC), {}, async (view) => {
      await waitDiagram(view);
      await view.settle();
      await press(view, 'full');
      await clickLink(view, '.md-diagram-stage', 1);
      const at = await view.eval(() => ({
        full: !!document.querySelector('.md-diagram-full'),
        focus: document.activeElement.textContent,
        top: Math.round(document.querySelector('.md-article h2').getBoundingClientRect().top - document.querySelector('.md-view').getBoundingClientRect().top),
      }));
      assert.equal(at.full, false);
      assert.equal(at.focus, 'Target');
      assert.ok(at.top >= 0 && at.top < 60, `the heading is at the top (${at.top})`);
      assert.deepEqual(await hrefs(view), []);
    });
    await h.use(tabHost(LINKS), {}, async (view) => {
      await waitStage(view);
      await view.settle();
      await clickLink(view, '.md-diagram-stage', 1);
      await view.page.waitForFunction(() => /only in the Markdown Preview/.test(document.querySelector('[role="status"]').textContent), { timeout: 3000, polling: 50 });
      assert.ok(await view.eval(() => document.querySelector('[role="status"]').getBoundingClientRect().width > 100), 'the message is visible too');
      assert.deepEqual(await hrefs(view), []);
    });
  });

  test('a link in a zoomed diagram opens with a real click; a pan that starts on a link does not open it', async (h) => {
    const steps = async (view, scope, boxSel) => {
      await clickLink(view, boxSel);
      await press(view, 'zoomIn', scope);
      await clickLink(view, boxSel);
      assert.deepEqual(await hrefs(view), ['https://example.com/a', 'https://example.com/a'], `${scope}: fit and zoomed`);
      await press(view, 'zoomIn', scope);
      const transform = () => view.eval((s) => document.querySelector(`${s} > svg`).style.transform, boxSel);
      const before = await transform();
      const at = await linkCentre(view, boxSel);
      await view.page.mouse.move(at.x, at.y);
      await view.page.mouse.down();
      await view.page.mouse.move(at.x - 40, at.y, { steps: 5 });
      await view.page.mouse.up();
      assert.notEqual(await transform(), before, `${scope}: the pan moved the diagram`);
      assert.equal((await hrefs(view)).length, 2, `${scope}: the pan opened nothing`);
      assert.equal(await view.eval(() => String(getSelection())), '', 'no text is selected');
      const still = await transform();
      await view.page.mouse.move(at.x + 30, at.y + 5, { steps: 3 });
      assert.equal(await transform(), still, 'the drag ended');
      // The click after a drag is ignored once, not the next key press.
      await sleep(20);
      await view.eval((s) => document.querySelector(`${s} a`).focus(), boxSel);
      await view.page.keyboard.press('Enter');
      assert.equal((await hrefs(view)).length, 3);
    };
    await h.use(mdHost('linked.md', LINKS_DOC), {}, async (view) => {
      await waitDiagram(view);
      await view.settle();
      await steps(view, '.md-article', '.md-article .mermaid');
    });
    await h.use(mdHost('linked.md', LINKS_DOC), {}, async (view) => {
      await waitDiagram(view);
      await press(view, 'full');
      await steps(view, '.md-diagram-full', '.md-diagram-stage');
    });
    await h.use(tabHost(LINKS), {}, async (view) => {
      await waitStage(view);
      await view.settle();
      await steps(view, '.md-diagram-full', '.md-diagram-stage');
    });
  });

  test('a press on a zoomed diagram that ends outside the box does not leave a drag behind', async (h) => {
    await h.use(mdHost('diagram.md', diagramDoc()), {}, async (view) => {
      await waitDiagram(view);
      await view.settle();
      await press(view, 'zoomIn');
      const r = await view.eval(() => {
        const b = document.querySelector('.md-article .mermaid').getBoundingClientRect();
        return { x: b.left + b.width / 2, top: b.top };
      });
      await view.page.mouse.move(r.x, r.top + 1);
      await view.page.mouse.down();
      await view.page.mouse.move(r.x, r.top - 1);
      await view.page.mouse.up();
      const transform = () => view.eval(() => document.querySelector('.md-article .mermaid > svg').style.transform);
      const before = await transform();
      await view.page.mouse.move(r.x, r.top + 20, { steps: 3 });
      await view.page.mouse.move(r.x + 40, r.top + 20, { steps: 3 });
      assert.equal(await transform(), before);
      assert.equal(await view.eval(() => !!document.querySelector('.md-diagram-dragging')), false);
    });
  });

  test('an image without alt text gets a name; one with alt text keeps it', async (h) => {
    const doc = `![](images/sample.png)\n\n![Named](images/sample.png)\n\n![](${DATA})\n\n![](images/sample.png "A title")\n`;
    await h.use(mdHost('alt.md', doc), {}, async (view) => {
      await view.settle();
      const names = await view.eval(() => [...document.querySelectorAll('.md-article img')].map((i) => [i.tabIndex, i.getAttribute('aria-label')]));
      assert.deepEqual(names, [[0, 'Image sample.png'], [0, null], [0, 'Image'], [0, 'A title']]);
    });
  });

  test('a theme change keeps the focus on the height edge, on a tool and on a link (Preview and diagram tab)', async (h) => {
    await h.use(mdHost('linked.md', LINKS_DOC), {}, async (view) => {
      await waitDiagram(view);
      await view.settle();
      let colour = 10;
      const redraw = async (svg, focusSel) => {
        const id = await view.eval((s, f) => (document.querySelector(f).focus(), document.querySelector(s).id), svg, focusSel);
        const name = await focused(view);
        await view.eval((c) => document.documentElement.style.setProperty('--vscode-editor-background', `#1020${c}`), colour++);
        await view.page.waitForFunction((s, old) => { const e = document.querySelector(s); return e && e.id !== old; }, { timeout: 10000, polling: 50 }, svg, id);
        assert.equal(await focused(view), name, focusSel);
        return name;
      };
      const names = [];
      for (const sel of ['.md-diagram-resize', '.md-diagram-btn[data-act="copy"]', '.mermaid a']) names.push(await redraw('.md-article .mermaid > svg', `.md-article ${sel}`));
      assert.deepEqual(names, ['md-diagram-resize', 'copy', 'link Start']);
    });
    await h.use(tabHost(LINKS), {}, async (view) => {
      await waitStage(view);
      const id = await view.eval(() => (document.querySelector('.md-diagram-stage a').focus(), document.querySelector('.md-diagram-stage > svg').id));
      await view.eval(() => document.documentElement.style.setProperty('--vscode-editor-background', '#102030'));
      await view.page.waitForFunction((old) => document.querySelector('.md-diagram-stage > svg').id !== old, { timeout: 10000, polling: 50 }, id);
      assert.equal(await focused(view), 'link Start');
    });
  });

  test('a small diagram in a narrow panel stays high enough for all its tools', async (h) => {
    await h.use(mdHost('diagram.md', diagramDoc()), {}, async (view) => {
      await waitDiagram(view);
      await view.eval(() => (document.querySelector('.md-article').style.maxWidth = '250px'));
      await view.settle();
      await view.eval(() => document.querySelector('.md-diagram-resize').focus());
      await view.page.keyboard.press('ArrowUp');
      await view.settle();
      const s = await view.eval(() => {
        const b = document.querySelector('.md-article .mermaid');
        return {
          missed: [...b.querySelectorAll('.md-diagram-btn')].filter((e) => {
            const r = e.getBoundingClientRect();
            return !e.contains(document.elementFromPoint(r.left + r.width / 2, r.top + r.height / 2));
          }).length,
          min: Number(b.querySelector('.md-diagram-resize').getAttribute('aria-valuemin')) - b.offsetHeight,
        };
      });
      assert.deepEqual(s, { missed: 0, min: 0 });
    });
  });

  test('image menu: from a link with text and from a summary with the keyboard; the mouse on the link text keeps the menu of VS Code', async (h) => {
    const doc = '[text ![In link](images/sample.png)](https://example.com/b)\n\n<details><summary>More <img alt="In summary" src="images/sample.png"></summary>\n\nBody.\n\n</details>\n';
    await h.use(mdHost('mixed.md', doc), {}, async (view) => {
      await view.settle();
      for (const sel of ['.md-article a', '.md-article summary']) {
        await view.eval((s) => document.querySelector(s).focus(), sel);
        await view.page.keyboard.down('Shift');
        await view.page.keyboard.press('F10');
        await view.page.keyboard.up('Shift');
        assert.deepEqual((await menu(view))?.items, ['Copy image', 'Open image', 'Open full screen'], sel);
        await view.page.keyboard.press('Escape');
        assert.ok(await view.eval((s) => document.activeElement === document.querySelector(s), sel), `${sel}: the focus is back`);
      }
      const kept = await view.eval(() => document.querySelector('.md-article a').dispatchEvent(new MouseEvent('contextmenu', { bubbles: true, cancelable: true })));
      assert.equal(kept, true);
      assert.equal(await menu(view), null);
    });
  });

  test('image menu: scrolling closes it; holding Enter does not choose an item', async (h) => {
    await h.use(mdHost('scroll.md', IMAGE_DOC + '\nfiller\n'.repeat(80)), { ignoreErrors: /remote\.invalid|ERR_/ }, async (view) => {
      await view.settle();
      await view.eval(recordClipboard);
      await view.eval(() => document.querySelector('img[alt="Local"]').focus());
      await view.page.keyboard.down('Enter');
      await view.page.keyboard.down('Enter'); // a repeat: no key up between
      assert.ok(await menu(view), 'still open');
      await view.page.keyboard.up('Enter');
      await sleep(200);
      assert.deepEqual(await view.eval(() => window.__clip), []);
      await view.page.mouse.move(400, 400);
      await view.page.mouse.wheel({ deltaY: 300 });
      await view.page.waitForFunction(() => !document.querySelector('.fv-menu'), { timeout: 3000, polling: 50 });
      assert.equal(await view.eval(() => document.activeElement.getAttribute('alt')), 'Local');
      assert.ok(await view.eval(() => document.querySelector('.md-view').scrollTop > 100), 'the focus does not scroll back');
    });
  });

  test('Open image: never another file than the picture shown, never a data-src of the document', async (h) => {
    const doc =
      '<picture><source media="(min-width: 1px)" srcset="images/sample.png"><img alt="Pic" src="images/light.png"></picture>\n\n' +
      '<img alt="Rel" src="https://remote.invalid/r.png" data-src="../../evil.md">\n\n<img alt="Cmd" src="https://remote.invalid/c.png" data-src="command:evil">\n';
    await h.use(mdHost('false.md', doc), { ignoreErrors: /remote\.invalid|ERR_|light\.png/, before: serveRemote }, async (view) => {
      await view.settle();
      const ask = (alt) => view.eval((a) => void document.querySelector(`img[alt="${a}"]`).dispatchEvent(new MouseEvent('contextmenu', { bubbles: true, cancelable: true, clientX: 50, clientY: 50 })), alt);
      await ask('Pic');
      assert.deepEqual((await menu(view)).items, ['Copy image', 'Open full screen']);
      for (const alt of ['Rel', 'Cmd']) {
        await ask(alt);
        await pick(view, 'Open image in browser');
      }
      assert.deepEqual(await hrefs(view), ['https://remote.invalid/r.png', 'https://remote.invalid/c.png']);
    });
  });

  test('a diagram source that is too long for its own tab: the button says so', async (h) => {
    const long = GRAPH + '%% comment line of the diagram\n'.repeat(6600);
    await h.use(mdHost('long.md', diagramDoc(long)), {}, async (view) => {
      await waitDiagram(view);
      await press(view, 'openTab');
      await view.page.waitForFunction(() => /too long/.test(document.querySelector('.md-status').textContent), { timeout: 3000, polling: 50 });
      assert.deepEqual(await view.posted('openDiagram'), []);
    });
  });
});
