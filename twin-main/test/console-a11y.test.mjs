import assert from 'node:assert/strict';
import { readFileSync } from 'node:fs';
import test from 'node:test';
import { runInNewContext } from 'node:vm';
import { renderSourceMarkdown } from '../dist/web/static/source-markdown.js';

const asset = name => readFileSync(new URL(`../dist/web/static/${name}`, import.meta.url), 'utf8');

test('skip navigation focuses the main landmark without replacing the route hash', () => {
  const html = asset('index.html');
  assert.match(html, /<a class="skip-link" href="#main">[^<]+<\/a>\s*<header>/);
  assert.match(html, /<main id="main" tabindex="-1"/);
  assert.doesNotMatch(html, /<summary aria-label="(?:Show instance status|Open page menu)"/);
  const app = asset('app.js');
  const handler = app.match(/document\.querySelector\('\.skip-link'\)[\s\S]*?\n\}\);/);
  assert.ok(handler);
  const calls = [];
  runInNewContext(handler[0], {
    document: { querySelector: () => ({ addEventListener: (type, listener) => {
      assert.equal(type, 'click');
      listener({ preventDefault: () => calls.push('prevent') });
    } }) },
    main: { focus: () => calls.push('focus') },
  });
  assert.deepEqual(calls, ['prevent', 'focus']);
});

test('source previews have named keyboard-accessible regions and escape code and language labels', () => {
  const html = renderSourceMarkdown('---\nname: Example\n---\n\n~~~js title\n<b>\n~~~\n\n~~~\nplain\n~~~\n');
  assert.deepEqual([...html.matchAll(/<pre tabindex="0" role="region" aria-label="([^"]+)">/g)].map(m => m[1]),
    ['YAML frontmatter', 'js code block', 'Code block']);
  assert.match(html, /<code class="language-js">&lt;b&gt;<\/code>/);
  assert.doesNotMatch(renderSourceMarkdown('~~~a"b\ntext\n~~~'), /a"b/);
});

test('danger text meets AA contrast on both themes without dimming metadata or paused rows', () => {
  const css = asset('styles-base.css');
  for (const selector of [':root', ':root[data-theme="light"]']) {
    const block = css.slice(css.indexOf(selector)).split('}')[0];
    const luminance = name => {
      const [, hex] = block.match(new RegExp(`--${name}:\\s*#([a-f0-9]{6})`));
      const [r, g, b] = hex.match(/../g).map(pair => {
        const v = parseInt(pair, 16) / 255;
        return v <= 0.04045 ? v / 12.92 : ((v + 0.055) / 1.055) ** 2.4;
      });
      return 0.2126 * r + 0.7152 * g + 0.0722 * b + 0.05;
    };
    for (const surface of ['bg', 'bg-elev', 'bg-elev2', 'bg-hover', 'bad-bg']) {
      const ratio = luminance('danger') / luminance(surface);
      assert.ok(Math.max(ratio, 1 / ratio) >= 4.5, `${selector} on ${surface}`);
    }
  }
  assert.doesNotMatch(asset('styles-pages.css'),
    /(?:\.chat-header \.copy-id-btn|\.sched-row-paused td:not\(\.col-actions\)|\.msg-group-head \.when)\s*\{[^}]*opacity:/);
});
