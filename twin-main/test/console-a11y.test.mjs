// Copyright (c) Microsoft Corporation.
// Licensed under the MIT License.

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
    ['local-history']);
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

test('Conversations, Schedules, and Access & credits empty states provide Fluent 2 hierarchy, next steps, and AA contrast', () => {
  const baseCss = asset('styles-base.css');
  const pagesCss = asset('styles-pages.css');
  const appJs = asset('app.js');
  const schedulesJs = asset('schedules-view.js');

  assert.match(pagesCss, /\.empty-state\.empty-state-card\s*\{[^}]*background:\s*var\(--bg-elev\)/);
  assert.match(pagesCss, /\.empty-state-title\s*\{[^}]*color:\s*var\(--text\)/);
  assert.match(pagesCss, /\.empty-state-body\s*\{[^}]*color:\s*var\(--text-secondary\)/);
  assert.match(pagesCss, /\.empty-state-secondary-link\s*\{[^}]*background:\s*var\(--bg-elev2\)/);

  const relativeLuminance = (hex) => {
    const [r, g, b] = hex.replace('#', '').match(/../g).map(pair => {
      const v = parseInt(pair, 16) / 255;
      return v <= 0.04045 ? v / 12.92 : ((v + 0.055) / 1.055) ** 2.4;
    });
    return 0.2126 * r + 0.7152 * g + 0.0722 * b;
  };
  const contrastRatio = (fg, bg) => {
    const l1 = relativeLuminance(fg);
    const l2 = relativeLuminance(bg);
    return (Math.max(l1, l2) + 0.05) / (Math.min(l1, l2) + 0.05);
  };

  const darkBlock = baseCss.match(/:root\s*\{([^}]+)\}/)?.[1];
  const lightBlock = baseCss.match(/:root\[data-theme="light"\]\s*\{([^}]+)\}/)?.[1];
  assert.ok(darkBlock && lightBlock);
  const token = (block, name) => block.match(new RegExp(`${name}:\\s*(#[0-9a-fA-F]{6})`))?.[1];
  for (const [label, block] of [['dark', darkBlock], ['light', lightBlock]]) {
    assert.ok(contrastRatio(token(block, '--text'), token(block, '--bg-elev')) >= 4.5, `${label} empty-state title contrast < 4.5`);
    assert.ok(contrastRatio(token(block, '--text-secondary'), token(block, '--bg-elev')) >= 4.5, `${label} empty-state body contrast < 4.5`);
    assert.ok(contrastRatio(token(block, '--text'), token(block, '--bg-elev2')) >= 4.5, `${label} empty-state secondary link contrast < 4.5`);
    assert.ok(contrastRatio(token(block, '--accent-on'), token(block, '--brand-bg')) >= 4.5, `${label} empty-state primary link contrast < 4.5`);
  }

  // Conversations empty state (h1 -> h2)
  assert.ok(appJs.includes("class: 'empty-state empty-state-card', 'aria-labelledby': 'conversations-empty-title'"));
  assert.ok(appJs.includes("h('h2', { id: 'conversations-empty-title', class: 'empty-state-title' }, 'No conversations yet')"));
  assert.ok(appJs.includes("h('a', { href: '#/settings', class: 'primary-link' }, 'Check bot connection')"));

  // Schedules empty state (Table + Timeline + filtered reset)
  assert.ok(schedulesJs.includes("class: 'empty-state empty-state-card', 'aria-labelledby': 'schedules-empty-title'"));
  assert.ok(schedulesJs.includes("buildEmptySchedules('table')"));
  assert.ok(schedulesJs.includes("buildEmptySchedules('timeline')"));
  assert.ok(schedulesJs.includes("'Reset filters'"));

  // Access & credits empty state (h1 -> h2 -> h3, rendered outside the 1142px
  // horizontal-scroll table container for WCAG 1.4.10 narrow-viewport reflow)
  assert.ok(appJs.includes("const emptySlot = h('div', { class: 'users-empty-slot', hidden: true });"));
  assert.ok(appJs.includes('host.append(tableScroll, emptySlot, footer);'));
  assert.ok(appJs.includes('tableScroll.hidden = !groups.length;'));
  assert.ok(appJs.includes("emptySlot.append(h('section', { class: 'empty-state empty-state-card', 'aria-labelledby': 'users-empty-title' }"));
  assert.ok(!appJs.includes("rows.append(h('section', { class: 'empty-state empty-state-card'"),
    'Access & credits empty state must not be placed inside .users-groups (min-width: 1142px)');
  assert.ok(appJs.includes("h('h3', { id: 'users-empty-title', class: 'empty-state-title' }, 'No identities observed yet.')"));
  assert.ok(appJs.includes("'Add an identity by ID'"));
  assert.ok(appJs.includes("'Clear search'"));
});

test('Schedules Reset filters clears search, selects All, and restores results in both Table and Timeline views', async () => {
  const prevDocument = globalThis.document;
  const prevNode = globalThis.Node;
  class FakeNode {}
  function makeNode(tag) {
    const listeners = new Map();
    const attrs = new Map();
    const node = Object.assign(new FakeNode(), {
      tagName: String(tag).toUpperCase(),
      children: [],
      attrs,
      value: '',
      className: '',
      style: {},
      setAttribute(k, v) { attrs.set(k, String(v)); if (k === 'class') this.className = String(v); },
      getAttribute(k) { return attrs.get(k) ?? null; },
      appendChild(child) { this.children.push(child); return child; },
      append(...items) { for (const item of items) this.children.push(item); },
      replaceChildren(...items) { this.children = [...items]; },
      addEventListener(type, fn) {
        if (!listeners.has(type)) listeners.set(type, []);
        listeners.get(type).push(fn);
      },
      dispatch(type) {
        if (type === 'click' && typeof this.onclick === 'function') this.onclick({ target: this });
        for (const fn of listeners.get(type) ?? []) fn({ target: this });
      },
      set innerHTML(v) { if (v === '') this.children = []; },
    });
    return node;
  }
  const textOf = (n) => typeof n === 'string' ? n : (n?.nodeValue ?? (n?.children ?? []).map(textOf).join(''));
  const findAll = (root, pred, out = []) => {
    if (!root || typeof root === 'string') return out;
    if (pred(root)) out.push(root);
    for (const c of root.children ?? []) findAll(c, pred, out);
    return out;
  };
  globalThis.Node = FakeNode;
  globalThis.document = {
    createElement: (tag) => makeNode(tag),
    createTextNode: (v) => Object.assign(new FakeNode(), { nodeValue: String(v) }),
  };
  try {
    const { createSchedulesView } = await import('../dist/web/static/schedules-view.js');
    const main = makeNode('main');
    const view = createSchedulesView({
      get: async (url) => url === '/api/twin/schedules'
        ? [{ id: 's1', displayName: 'Morning Digest', cron: '0 9 * * 1-5', agentId: 'agent.main', conversationId: 'c1', enabled: true }]
        : [{ id: 'c1', displayName: 'General', kind: 'channel' }],
      post: async () => ({}),
      patch: async () => ({}),
      del: async () => ({}),
      field: () => makeNode('div'),
      navigate: () => {},
      registerUnsavedForm: () => {},
      showToast: () => {},
      main,
    });
    await view.renderSchedulesList();

    const searchInput = findAll(main, (n) => n.tagName === 'INPUT' && n.getAttribute('type') === 'search')[0];
    const pausedBtn = findAll(main, (n) => n.tagName === 'BUTTON' && textOf(n).startsWith('Paused'))[0];
    const allBtn = findAll(main, (n) => n.tagName === 'BUTTON' && textOf(n).startsWith('All'))[0];
    const timelineBtn = findAll(main, (n) => n.tagName === 'BUTTON' && textOf(n).includes('Timeline'))[0];
    assert.ok(searchInput && pausedBtn && allBtn && timelineBtn);

    // Table view: filter to empty -> Reset filters restores table
    pausedBtn.dispatch('click');
    searchInput.value = 'no-such-schedule';
    searchInput.dispatch('input');
    assert.ok(textOf(main).includes('No matching schedules'));
    const resetTableBtn = findAll(main, (n) => n.tagName === 'BUTTON' && textOf(n) === 'Reset filters')[0];
    assert.ok(resetTableBtn, 'Table empty state must expose Reset filters');
    resetTableBtn.dispatch('click');
    assert.equal(searchInput.value, '');
    assert.equal(allBtn.getAttribute('aria-pressed'), 'true');
    assert.ok(textOf(main).includes('Morning Digest'), 'Table view must restore schedule after Reset filters');

    // Timeline view: filter to empty -> Reset filters restores timeline
    timelineBtn.dispatch('click');
    pausedBtn.dispatch('click');
    searchInput.value = 'no-such-schedule';
    searchInput.dispatch('input');
    assert.ok(textOf(main).includes('No matching schedules'), 'Timeline filtered-empty state must show No matching schedules');
    const resetTimelineBtn = findAll(main, (n) => n.tagName === 'BUTTON' && textOf(n) === 'Reset filters')[0];
    assert.ok(resetTimelineBtn, 'Timeline empty state must expose Reset filters');
    resetTimelineBtn.dispatch('click');
    assert.equal(searchInput.value, '');
    assert.equal(allBtn.getAttribute('aria-pressed'), 'true');
    assert.ok(textOf(main).includes('Morning Digest'), 'Timeline view must restore schedule after Reset filters');
  } finally {
    globalThis.document = prevDocument;
    globalThis.Node = prevNode;
  }
});

test('every botSetting key mapped in app.js makeConfigSection exists in SETTINGS_ENTRIES', () => {
  const app = asset('app.js');
  const match = app.match(/const botSetting = \{([\s\S]*?)\}\[key\];/);
  assert.ok(match, 'expected botSetting map in makeConfigSection');
  const values = [...match[1].matchAll(/:\s*'([^']+)'/g)].map(m => m[1]);
  assert.ok(values.length > 0, 'botSetting map should contain at least one entry');
  for (const settingKey of values) {
    assert.ok(
      Object.hasOwn(SETTINGS_ENTRIES, settingKey),
      `app.js botSetting maps to missing SETTINGS_ENTRIES key '${settingKey}'`,
    );
  }
});

test('Console header compacts cleanly across narrow viewports without clipping status', () => {
  const html = asset('index.html');
  const shellCss = asset('styles-shell.css');
  const mediaBlock = (source, query) => {
    const start = source.indexOf(query);
    assert.ok(start >= 0, `missing ${query} block`);
    const open = source.indexOf('{', start);
    let depth = 0;
    for (let i = open; i < source.length; i++) {
      if (source[i] === '{') depth++;
      else if (source[i] === '}' && --depth === 0) return source.slice(open + 1, i);
    }
    throw new Error(`unclosed ${query} block`);
  };

  assert.ok(html.includes('class="status-summary-sep"'), 'status summary separator is selectable for narrow compaction');
  const media1464 = mediaBlock(shellCss, '@media (max-width: 1464px)');
  assert.match(media1464, /header\s*\{[^}]*grid-template-columns:\s*minmax\(0, auto\) minmax\(0, 1fr\) auto/);
  const media780 = mediaBlock(shellCss, '@media (max-width: 780px)');
  assert.match(media780, /\.status-summary-sep,\s*#status-summary-latency\s*\{\s*display:\s*none;\s*\}/);
  const media640 = mediaBlock(shellCss, '@media (max-width: 640px)');
  assert.match(media640, /\.brand \.muted\s*\{\s*display:\s*none;\s*\}/);
  const media520 = mediaBlock(shellCss, '@media (max-width: 520px)');
  assert.match(media520, /header\s*\{\s*grid-template-columns:\s*minmax\(0, 1fr\) auto;/);
  assert.match(media520, /\.brand\s*\{\s*display:\s*none;\s*\}/);
  assert.match(media520, /\.restart-menu \.route-menu\s*\{\s*left:\s*auto;\s*right:\s*0;\s*\}/);
});
