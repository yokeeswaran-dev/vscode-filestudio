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
        await view.page.keyboard.press('Tab');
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
