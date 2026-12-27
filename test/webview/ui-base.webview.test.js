// The shared look (tokens in BASE and shared classes in CONTROLS of media/viewer.css): text contrast in 8 themes, one bar,
// focus ring, high contrast and Reduce Motion for every format.
'use strict';
const assert = require('node:assert/strict');
const H = require('./harness');
const { mdHost } = require('./md-host');

const DOC = '# One\n\nText\n\n## Two\n';
const VIEWS = {
  sheet: () => H.sheetHost('styled.xlsx', () => H.sample('styled.xlsx')),
  csv: () => H.csvHost('a.csv', 'a,b\n1,2\n'),
  markdown: () => mdHost('a.md', DOC),
  pdf: () => H.pdfHost('sample.pdf', () => H.sample('sample.pdf')),
  pptx: () => H.pptxHost('sample.pptx', () => H.sample('sample.pptx')),
};
/** Published colours of tinted themes, set over the light or dark variables of the page. */
const TINTED = {
  'Solarized Light': ['light', { 'editor-background': '#fdf6e3', 'editor-foreground': '#657b83', foreground: '#616161', focusBorder: '#b49471', 'textLink-foreground': '#006ab1' }],
  Monokai: ['dark', { 'editor-background': '#272822', 'editor-foreground': '#f8f8f2', foreground: '#cccccc', focusBorder: '#99947c', 'textLink-foreground': '#3794ff' }],
  'One Dark': ['dark', { 'editor-background': '#282c34', 'editor-foreground': '#abb2bf', foreground: '#cccccc', focusBorder: '#3e4452', 'textLink-foreground': '#61afef' }],
  'GitHub Dark': ['dark', { 'editor-background': '#0d1117', 'editor-foreground': '#e6edf3', foreground: '#e6edf3', focusBorder: '#1f6feb', 'textLink-foreground': '#2f81f7' }],
};

/** In the page: contrast of token pairs, resolved by the browser. */
const pairs = () => {
  const ctx = Object.assign(document.createElement('canvas'), { width: 1, height: 1 }).getContext('2d', { willReadFrequently: true });
  const probe = document.body.appendChild(document.createElement('span'));
  const lum = (token) => {
    probe.style.color = `var(--fs-${token})`;
    ctx.fillStyle = getComputedStyle(probe).color;
    ctx.fillRect(0, 0, 1, 1);
    const [r, g, b] = [...ctx.getImageData(0, 0, 1, 1).data].map((v) => ((v /= 255) <= 0.03928 ? v / 12.92 : ((v + 0.055) / 1.055) ** 2.4));
    return 0.2126 * r + 0.7152 * g + 0.0722 * b;
  };
  const ratio = (a, b) => {
    const [x, y] = [lum(a), lum(b)];
    return Math.round(((Math.max(x, y) + 0.05) / (Math.min(x, y) + 0.05)) * 100) / 100;
  };
  const out = {};
  for (const back of ['page', 'soft', 'mid', 'raised', 'float']) for (const text of ['ink', 'muted', 'accent-ink', 'ring']) out[`${text}/${back}`] = ratio(text, back);
  probe.remove();
  return out;
};

/** In the page: contrast of the text of an element (or of its pseudo-element) with what is behind it. */
const textRatio = (selector, pseudo) => {
  const ctx = Object.assign(document.createElement('canvas'), { width: 1, height: 1 }).getContext('2d', { willReadFrequently: true });
  const el = document.querySelector(selector);
  const backs = pseudo ? [getComputedStyle(el, pseudo).backgroundColor] : [];
  for (let e = el; e; e = e.parentElement) backs.push(getComputedStyle(e).backgroundColor);
  const lum = (colours) => {
    ctx.clearRect(0, 0, 1, 1);
    for (const c of colours) {
      ctx.fillStyle = c;
      ctx.fillRect(0, 0, 1, 1);
    }
    const [r, g, b] = [...ctx.getImageData(0, 0, 1, 1).data].map((v) => ((v /= 255) <= 0.03928 ? v / 12.92 : ((v + 0.055) / 1.055) ** 2.4));
    return 0.2126 * r + 0.7152 * g + 0.0722 * b + 0.05;
  };
  const [a, b] = [lum(backs.reverse()), lum([...backs, getComputedStyle(el, pseudo).color])];
  return Math.round((Math.max(a, b) / Math.min(a, b)) * 100) / 100;
};
const setColours = (view, vars) => view.eval((v) => { for (const k in v) document.documentElement.style.setProperty(`--vscode-${k}`, v[k]); }, vars);

H.suite('shared look: tokens and classes of all formats', ({ test }) => {
  test('text tokens have 4.5:1 or more in 8 themes (7:1 in high contrast); icons and the focus ring 3:1 or more', async (h) => {
    const themes = { ...Object.fromEntries(['light', 'dark', 'hc', 'hcl'].map((t) => [t, [t, {}]])), ...TINTED };
    for (const [name, [theme, vars]] of Object.entries(themes)) {
      await h.use(VIEWS.csv(), { theme }, async (view) => {
        await view.eval((v) => { for (const k in v) document.documentElement.style.setProperty(`--vscode-${k}`, v[k]); }, vars);
        const r = await view.eval(pairs);
        if (process.env.FS_PRINT_CONTRAST) console.log(name, JSON.stringify(r));
        for (const [pair, ratio] of Object.entries(r)) {
          // muted text is not used on the raised part of a group
          if (pair === 'muted/raised') continue;
          const min = !/^(ink|muted)/.test(pair) && pair !== 'accent-ink/page' ? 3 : theme.startsWith('hc') ? 7 : 4.5;
          assert.ok(ratio >= min, `${name} ${pair}: ${ratio} < ${min}`);
        }
      });
    }
  });

  test('Find: the current match has 4.5:1 with the find colours of the VS Code themes; a PDF marks it with a frame', async (h) => {
    // editor.findMatchBackground: default light and dark, Dark Modern, Quiet Light, Dark 2026
    for (const [theme, back] of [['light', '#a8ac94'], ['dark', '#515c6a'], ['dark', '#9e6a03'], ['light', '#bf9cac'], ['dark', '#27678290']]) {
      await h.use(VIEWS.markdown(), { theme }, async (view) => {
        await setColours(view, { 'editor-findMatchBackground': back, 'editor-selectionBackground': '#123456' });
        assert.equal(await view.eval(() => getComputedStyle(document.querySelector('.md-article p'), '::selection').backgroundColor), 'rgb(18, 52, 86)', 'the text inherits the colour of selected text');
        const ratio = await view.eval(textRatio, '.md-article p', '::highlight(md-find-current)');
        assert.ok(ratio >= 4.5, `${theme} ${back}: ${ratio}`);
      });
    }
    await h.use(VIEWS.pdf(), {}, async (view) => {
      await view.page.waitForSelector('.pdfViewer .page canvas');
      await view.page.keyboard.down('Control');
      await view.page.keyboard.press('f');
      await view.page.keyboard.up('Control');
      await view.page.keyboard.type('the');
      await view.page.waitForSelector('.textLayer .highlight.selected');
      const [one, other] = await view.eval(() => ['.selected', ':not(.selected)'].map((s) => { const c = getComputedStyle(document.querySelector(`.textLayer .highlight${s}`)); return [c.backgroundColor, c.outlineStyle]; }));
      assert.deepEqual([one[1], other[1]], ['solid', 'none']);
      assert.equal(other[0], 'rgba(234, 92, 0, 0.33)', 'the match colour of the other formats');
    });
  });

  test('tinted themes: the number format, its chosen entry, code colours and the text of an empty file are easy to read', async (h) => {
    const CODE = '```json\n{ "a": true, "b": 1 }\n```\n';
    for (const [name, [theme, vars]] of Object.entries({ light: ['light', {}], ...TINTED })) {
      const check = async (view, selector, min = 4.5) => {
        const ratio = await view.eval(textRatio, selector);
        assert.ok(ratio >= min, `${name} ${selector}: ${ratio}`);
      };
      const styled = VIEWS.sheet();
      const receive = styled.receive;
      styled.receive = async (m) => (await receive(m)).map((x) => (x.type === 'init' ? { ...x, readOnly: false, editState: { editable: true, kinds: ['style'] } } : x));
      await h.use(styled, { theme }, async (view) => {
        await setColours(view, vars);
        await view.page.click('.fv-toolbar button:has(.fv-tb-format)');
        await view.page.waitForSelector('.fv-menu-item[aria-checked="true"]:focus'); // the fill of the button comes in 140 ms
        await view.after(200);
        await check(view, '.fv-tb-format');
        await check(view, '.fv-menu-item[aria-checked="true"] .fv-menu-label');
      });
      await h.use(mdHost('a.md', CODE), { theme }, async (view) => {
        await setColours(view, vars);
        for (const token of ['attr', 'keyword', 'number']) await check(view, `.hljs-${token}`);
      });
      await h.use(H.csvHost('empty.csv', ''), { theme }, async (view) => {
        await setColours(view, vars);
        await check(view, '.fv-empty-hint span', name === 'Solarized Light' ? 4.1 : 4.5); // 4.13 is the text colour of that theme
      });
    }
  });

  test('a quiet button on a floating bar shows its fill; a field keeps its clear border on hover in high contrast', async (h) => {
    for (const theme of ['light', 'dark', 'hc', 'hcl']) {
      await h.use(VIEWS.csv(), { theme }, async (view) => {
        await view.settle();
        const r = await view.eval(() => {
          const bar = document.body.appendChild(Object.assign(document.createElement('div'), { className: 'fv-float', innerHTML: '<button class="fv-btn fv-btn-secondary">x</button>' }));
          const ctx = Object.assign(document.createElement('canvas'), { width: 1, height: 1 }).getContext('2d');
          const lum = (e) => {
            ctx.fillStyle = getComputedStyle(e).backgroundColor;
            ctx.fillRect(0, 0, 1, 1);
            const [r, g, b] = [...ctx.getImageData(0, 0, 1, 1).data].map((v) => ((v /= 255) <= 0.03928 ? v / 12.92 : ((v + 0.055) / 1.055) ** 2.4));
            return 0.2126 * r + 0.7152 * g + 0.0722 * b + 0.05;
          };
          const [a, b] = [lum(bar), lum(bar.firstChild)];
          bar.remove();
          return Math.max(a, b) / Math.min(a, b);
        });
        if (theme.startsWith('hc')) {
          const border = () => view.eval(() => getComputedStyle(document.querySelector('.fv-namebox')).borderTopColor);
          await view.page.hover('.fv-namebox');
          const active = await view.eval(() => { const p = document.body.appendChild(document.createElement('i')); p.style.color = 'var(--fs-ring)'; const c = getComputedStyle(p).color; p.remove(); return c; });
          assert.equal(await border(), active, theme);
        } else assert.ok(r >= 1.15, `${theme}: ${r}`);
      });
    }
  });

  test('every format has the shared bar: 40 to 48px high at 1280 px, and nothing goes past the edge at 220, 420 and 1280 px', async (h) => {
    for (const [kind, host] of Object.entries(VIEWS)) {
      for (const width of [220, 420, 1280]) {
        await h.use(host(), { width }, async (view) => {
          await view.page.waitForSelector('.fv-bar');
          await view.settle();
          const r = await view.eval(() => ({
            bar: [...document.querySelectorAll('.fv-bar')].find((b) => b.offsetHeight).offsetHeight,
            // a part that shrinks (formula, title) may be narrow; a button or a group may not leave the panel
            out: [...document.querySelectorAll('.fv-bar button, .fv-bar .fv-group')].filter((e) => e.offsetParent && e.getBoundingClientRect().right > innerWidth + 0.5).map((e) => e.className),
            small: [...document.querySelectorAll('.fv-bar button')].filter((e) => e.offsetParent && Math.min(e.offsetWidth, e.offsetHeight) < 24).map((e) => e.className),
          }));
          assert.deepEqual([r.out, r.small], [[], []], `${kind} ${width}`);
          if (width === 1280) assert.ok(r.bar >= 40 && r.bar <= 48, `${kind}: bar ${r.bar}px`);
        });
      }
    }
  });

  test('a low panel has a compact bar', (h) =>
    h.use(VIEWS.pdf(), { height: 400 }, async (view) => {
      assert.equal(await view.eval(() => document.querySelector('.fv-bar').offsetHeight), 40);
    }));

  test('the Preview | Edit switch keeps its size when the mode changes', (h) =>
    h.use(VIEWS.markdown(), {}, async (view) => {
      const width = () => view.eval(() => document.querySelector('.fv-seg').getBoundingClientRect().width);
      const before = await width();
      await view.page.click('.md-mode-btn[data-mode="wysiwyg"]');
      await view.page.waitForSelector('.md-mode-btn[data-mode="wysiwyg"][aria-checked="true"]');
      assert.equal(await width(), before);
    }));

  test('the keyboard focus is a 2px ring; high contrast draws lines and no shadow; Reduce Motion stops the transitions', async (h) => {
    for (const theme of ['light', 'hc', 'hcl']) {
      await h.use(VIEWS.markdown(), { theme }, async (view) => {
        await view.settle();
        // Backwards: nothing follows the text, so Tab would leave the page, and without the focus it has no ring.
        await view.page.keyboard.down('Shift');
        await view.page.keyboard.press('Tab');
        await view.page.keyboard.up('Shift');
        await view.page.focus('.md-toolbar [aria-label="Find"]');
        const r = await view.eval(() => {
          const s = getComputedStyle(document.activeElement);
          return { ring: `${s.outlineStyle} ${s.outlineWidth}`, border: s.borderTopColor, motion: s.transitionDuration, shadow: getComputedStyle(document.body).getPropertyValue('--fs-shadow').trim() };
        });
        assert.equal(r.ring, 'solid 2px', theme);
        assert.notEqual(r.motion, '0s');
        if (theme !== 'light') {
          assert.doesNotMatch(r.border, /, 0\)$/, `${theme}: a button has a border`);
          assert.equal(r.shadow, 'none');
        }
        await view.eval(() => document.body.classList.add('vscode-reduce-motion'));
        assert.equal(await view.eval(() => getComputedStyle(document.activeElement).transitionDuration), '0s');
      });
    }
  });
});
