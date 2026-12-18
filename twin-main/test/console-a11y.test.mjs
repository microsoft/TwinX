import assert from 'node:assert/strict';
import { readFileSync } from 'node:fs';
import test from 'node:test';
import { runInNewContext } from 'node:vm';
import { renderSourceMarkdown } from '../dist/web/static/source-markdown.js';
import { SETTINGS_ENTRIES, SETTINGS_GROUPS } from '../dist/web/static/settings-navigation.js';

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

async function renderSetting(startMarker, endMarker, status, put) {
  const app = asset('app.js');
  const start = app.indexOf(startMarker);
  const end = app.indexOf(endMarker, start);
  assert.ok(start >= 0 && end > start);
  const h = (tag, attrs, ...children) => ({
    tag, attrs, id: attrs?.id, children, addEventListener(event, handler) { this[event] = handler; },
    appendChild(child) { this.children.push(child); },
    replaceChildren(...nodes) { this.children = nodes; },
  });
  const page = h('div');
  runInNewContext(app.slice(start, end), {
    h, page, SETTING_LABELS: { taskProgress: 'Task progress' }, settingsCard: () => h('details'),
    setSettingsValue(card, value) { card.value = value; },
    previewDefaultBadge: () => h('span', { 'data-kind': 'preview' }, 'Preview'),
    get: async () => status, put, showToast() {},
  });
  await new Promise(resolve => setImmediate(resolve));
  return page.children[0];
}

test('Preview defaults mark only the applicable cards and the main task progress control', async () => {
  assert.deepEqual(Object.keys(SETTINGS_ENTRIES).filter(key => SETTINGS_ENTRIES[key].previewDefault).sort(),
    ['local-history', 'message-checks']);
  const card = await renderSetting('const taskProgressCard = settingsCard(', '// --- SUB-AGENT TRACKERS',
    { configured: { enabled: false, visibility: 'owner' }, stored: { enabled: false } });
  const row = card.children.at(-1).children[0];
  assert.equal(row.children[0].attrs.for, 'main-agent-tracker-enabled');
  assert.equal(row.children[0].children[1].value, 'off', 'a saved Off is still shown');
  assert.equal(row.children[1].attrs['data-kind'], 'preview');
  assert.equal(row.children[2].attrs.for, 'main-agent-tracker-visibility');
});

test('local history shows the inherited default and keeps a saved Off after the Console responds', async () => {
  const card = await renderSetting('const refreshLocalHistory =', '// --- OWNER 1:1 MESSAGE THREADS',
    { enabled: true, stored: null }, async (_url, { enabled }) => ({ enabled, stored: { enabled } }));
  const select = () => card.children[0].children[0].children[1];
  assert.equal(card.value, 'On');
  assert.equal(select().value, 'default');
  select().value = 'off';
  await select().change();
  assert.equal(card.value, 'Off');
  assert.equal(select().value, 'off');
});

test('danger text and Preview badges meet AA contrast on both themes without dimming metadata or paused rows', () => {
  const css = asset('styles-base.css');
  assert.match(asset('styles-pages.css'), /\.settings-tag\[data-kind="preview"\]\s*\{[^}]*color:\s*var\(--info-fg\)[^}]*background:\s*var\(--info-bg\)/);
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
    const preview = luminance('info-fg') / luminance('info-bg');
    assert.ok(Math.max(preview, 1 / preview) >= 4.5, `${selector} Preview badge`);
    for (const surface of ['bg', 'bg-elev', 'bg-elev2', 'bg-hover', 'bad-bg']) {
      const ratio = luminance('danger') / luminance(surface);
      assert.ok(Math.max(ratio, 1 / ratio) >= 4.5, `${selector} on ${surface}`);
    }
  }
  assert.doesNotMatch(asset('styles-pages.css'),
    /(?:\.chat-header \.copy-id-btn|\.sched-row-paused td:not\(\.col-actions\)|\.msg-group-head \.when)\s*\{[^}]*opacity:/);
});

test('every settingsCard key in app.js maps to a mounted SETTINGS_GROUPS section', () => {
  const groupIds = new Set(SETTINGS_GROUPS.map(g => g.id));
  const blockKeys = new Set(SETTINGS_GROUPS.flatMap(g => g.blocks.flatMap(([, keys]) => keys)));
  const cardKeys = [...asset('app.js').matchAll(/settingsCard\([^\n]*,\s*'([a-z0-9-]+)'\s*\)/g)].map(m => m[1]);
  assert.ok(cardKeys.length > 0, 'expected settingsCard keys in app.js');
  for (const key of cardKeys) {
    const entry = SETTINGS_ENTRIES[key];
    assert.ok(entry, `missing SETTINGS_ENTRIES entry for '${key}'`);
    assert.ok(blockKeys.has(key) || groupIds.has(entry.group),
      `settingsCard '${key}' points to unmounted group '${entry.group}'`);
  }
});
