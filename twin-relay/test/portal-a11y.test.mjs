// Copyright (c) Microsoft Corporation.
// Licensed under the MIT License.

import assert from 'node:assert/strict';
import test from 'node:test';
import { runInNewContext } from 'node:vm';
import {
  renderAdminAdmins,
  renderAdminBots,
  renderAdminCreators,
  renderAdminSettings,
  renderBotDetail,
  renderBotsList,
  renderPeerJoinPage,
  renderRegisterForm,
  renderUsersList,
  shell,
} from '../dist/portal/pages.js';
import { renderPortalNetwork } from '../dist/portal/network-page.js';
import { handbookBody, loadHandbook } from '../dist/portal/handbook.js';
import { renderManifestEditor } from '../dist/portal/manifest-editor.js';
import { renderRoutingAdminPage } from '../dist/portal/routing-admin-page.js';

const session = {
  oid: '11111111-1111-4111-8111-111111111111',
  upn: 'owner@example.test',
  name: 'Alex Owner',
  exp: Date.now() + 60_000,
  csrfToken: 'csrf-token',
};

const sampleBot = {
  botAppId: '22222222-2222-4222-8222-222222222222',
  displayName: 'Atlas',
  ownerOid: session.oid,
  ownerUpn: session.upn,
  ownerDisplayName: session.name,
  uamiName: 'uami-1',
  uamiResourceId: '/uami-1',
  azureBotName: 'bot-1',
  manifestId: '33333333-3333-4333-8333-333333333333',
  iconColor: null,
  iconOutline: null,
  presetSlug: 'robot',
  status: 'active',
  provisioningMode: 'auto',
  adminEnabled: null,
  revision: 'r1',
  createdAt: 1,
  updatedAt: 1,
};

function relativeLuminance(hex) {
  let raw = hex.replace('#', '');
  if (raw.length === 3) raw = raw.split('').map(c => c + c).join('');
  const [r, g, b] = [0, 2, 4].map(i => {
    const v = parseInt(raw.slice(i, i + 2), 16) / 255;
    return v <= 0.03928 ? v / 12.92 : ((v + 0.055) / 1.055) ** 2.4;
  });
  return 0.2126 * r + 0.7152 * g + 0.0722 * b;
}

function contrastRatio(fg, bg) {
  const l1 = relativeLuminance(fg);
  const l2 = relativeLuminance(bg);
  return (Math.max(l1, l2) + 0.05) / (Math.min(l1, l2) + 0.05);
}

test('public home preserves visible names, reaction text and AA contrast for scenario tabs', () => {
  const { home } = loadHandbook().book;
  assert.match(home, /<symbol id="i-twin" viewBox="0 0 40 40">[\s\S]*?fill="currentColor" stroke="none"\/><\/symbol>/);
  const brands = [...home.matchAll(/<a class="brand"[^>]*aria-label="([^"]+)"[^>]*>([\s\S]*?)<\/a>/g)];
  assert.equal(brands.length, 2);
  for (const [, label, content] of brands) {
    assert.match(content, /<use href="#i-twin"\/>/);
    assert.match(content, /<svg class="wordmark" aria-hidden="true" focusable="false"/);
    assert.match(content, /<span class="sr-only">TwinX<\/span>/);
    assert.equal(label, 'TwinX home');
  }
  assert.match(home, /<span class="teams-reaction"><span aria-hidden="true">.*?<\/span><span class="sr-only">1 thumbs-up reaction<\/span>/);
  const badge = home.match(/\.scenario-tabs label span\s*\{([^}]+)\}/);
  assert.ok(badge);
  assert.doesNotMatch(badge[1], /opacity:/);
  for (const id of ['context', 'action']) {
    const [, color, tint] = home.match(new RegExp(`label\\[for="scenario-${id}"\\]\\s*\\{\\s*--accent: var\\((--\\w+)\\); --tint: (#[a-f0-9]+)`));
    const [, accent] = home.match(new RegExp(`${color}: (#[a-f0-9]+)`));
    assert.ok(contrastRatio(accent, tint) >= 4.5, id);
    assert.ok(contrastRatio('#fff', accent) >= 4.5, `${id} selected`);
  }
});

test('rendered Portal pages expose one <main>, one <h1>, and a skip-to-content link', () => {
  const { book, revision } = loadHandbook();
  const list = {
    q: '', sort: 'createdAt', order: 'desc', page: 1, pageSize: 25, total: 1,
    sortOptions: [{ value: 'createdAt', label: 'Created' }],
  };
  const pages = [
    ['/portal/', renderBotsList({ session, myBots: [sampleBot], canCreate: true, showNetwork: true, isAdmin: true, role: 'admin' })],
    ['/portal?tab=network', renderPortalNetwork({
      session, role: 'admin', isAdmin: true,
      view: { ownedBots: [sampleBot], bots: [], scopes: [], warnings: [] },
    })],
    ['/portal/bots/:id', renderBotDetail({
      session, bot: sampleBot, isOwner: true, canDeprovision: true, isAdmin: true, role: 'admin', connection: null,
    })],
    ['/portal/register', renderRegisterForm({
      session, role: 'admin', publicBaseUrl: 'https://relay.example.test', presets: [],
    })],
    ['/portal/guides', shell('Twin handbook', session, handbookBody(book, revision), { isAdmin: true, role: 'admin' })],
    ['/portal/guides/troubleshooting', shell('Troubleshooting', session, handbookBody(book, revision, 'troubleshooting'), { isAdmin: true, role: 'admin' })],
    ['/portal/peer/join', renderPeerJoinPage({ session, role: 'admin', isAdmin: true, eligible: false, canJoin: true })],
    ['/portal/admin/bots', renderAdminBots({ session, bots: [sampleBot], fleetConnections: {}, list })],
    ['/portal/admin/users', renderUsersList({ session, rows: [], patterns: [], list })],
    ['/portal/admin/creators', renderAdminCreators({ session, allowedCreators: [] })],
    ['/portal/admin/admins', renderAdminAdmins({ session, dbAdmins: [], envAdmins: [] })],
    ['/portal/admin/settings', renderAdminSettings({ session, botOfflineAutoReply: '', revision: 'r1', maxOfflineReplyLength: 500 })],
    ['/portal/admin/manifest-templates', renderManifestEditor(session)],
    ['/portal/admin/routing', renderRoutingAdminPage(session, {
      instanceId: '0', settings: null, instances: [], routes: [], bypass: [],
      filters: { q: '', instanceId: '' },
      pagination: { page: 1, total: 0, totalPages: 1 },
      bypassPagination: { page: 1, total: 0, totalPages: 1 },
      currentUserOid: session.oid,
    })],
  ];

  for (const [route, html] of pages) {
    assert.equal((html.match(/<main\b/gi) ?? []).length, 1, `${route} must render exactly one <main>`);
    assert.equal((html.match(/<\/main>/gi) ?? []).length, 1, `${route} must close exactly one </main>`);
    assert.equal((html.match(/<h1\b/gi) ?? []).length, 1, `${route} must render exactly one <h1>`);
    assert.match(html, /<a class="skip-link" href="#main-content">Skip to main content<\/a>/, `${route} must include skip link`);
    assert.match(html, /<main id="main-content" class="wrap\b[^"]*" tabindex="-1"/, `${route} must target #main-content`);
    const headerMatch = html.match(/<header\b[^>]*>([\s\S]*?)<\/header>/i);
    assert.ok(headerMatch, `${route} must include <header>`);
    assert.doesNotMatch(headerMatch[1], /<h1\b/i, `${route} header brand must not use <h1>`);
  }
});

test('Portal CSS Fluent 2 Light and Dark tokens satisfy WCAG 2.1 AA 4.5:1 contrast', () => {
  const html = shell('Contrast', session, '', { isAdmin: true, role: 'admin' });
  const parseTokens = (block) => {
    const tokens = new Map();
    for (const [, name, hex] of block.matchAll(/(--[a-z0-9-]+):\s*(#[0-9a-fA-F]{3,6})/g)) {
      tokens.set(name, hex);
    }
    return tokens;
  };
  const lightMatch = html.match(/:root\s*\{([^}]+)\}/);
  const darkMatch = html.match(/:root\[data-theme="dark"\]\s*\{([^}]+)\}/);
  assert.ok(lightMatch, 'missing :root Light Fluent 2 tokens');
  assert.ok(darkMatch, 'missing :root[data-theme="dark"] Dark Fluent 2 tokens');
  assert.match(html, /@media\s*\(prefers-color-scheme:\s*dark\)/, 'missing system dark-mode readiness');
  assert.match(html, /role="group" aria-label="Color theme"[\s\S]*data-theme="light"[\s\S]*data-theme="dark"/, 'missing Portal Light/Dark theme picker');

  for (const [themeName, block] of [['light', lightMatch[1]], ['dark', darkMatch[1]]]) {
    const t = parseTokens(block);
    const get = (name) => {
      const value = t.get(name);
      assert.ok(value, `missing ${themeName} token ${name}`);
      return value;
    };
    assert.ok(contrastRatio(get('--accent-on'), get('--brand-bg')) >= 4.5, `${themeName} primary button contrast < 4.5`);
    assert.ok(contrastRatio(get('--accent-on'), get('--brand-bg-hover')) >= 4.5, `${themeName} primary button hover contrast < 4.5`);
    assert.ok(contrastRatio('#ffffff', get('--danger-bg')) >= 4.5, `${themeName} danger button contrast < 4.5`);
    assert.ok(contrastRatio(get('--text'), get('--bg')) >= 4.5, `${themeName} body text on canvas < 4.5`);
    assert.ok(contrastRatio(get('--text'), get('--bg-elev')) >= 4.5, `${themeName} body text on card < 4.5`);
    assert.ok(contrastRatio(get('--text-muted'), get('--bg')) >= 4.5, `${themeName} muted text on canvas < 4.5`);
    assert.ok(contrastRatio(get('--text-muted'), get('--bg-elev')) >= 4.5, `${themeName} muted text on card < 4.5`);
    assert.ok(contrastRatio(get('--accent'), get('--bg-elev')) >= 4.5, `${themeName} link on card < 4.5`);
    assert.ok(contrastRatio(get('--accent'), get('--bg')) >= 4.5, `${themeName} link on canvas < 4.5`);
    assert.ok(contrastRatio(get('--ok-fg'), get('--ok-bg')) >= 4.5, `${themeName} ok badge contrast < 4.5`);
    assert.ok(contrastRatio(get('--warn-fg'), get('--warn-bg')) >= 4.5, `${themeName} warn badge contrast < 4.5`);
    assert.ok(contrastRatio(get('--bad-fg'), get('--bad-bg')) >= 4.5, `${themeName} disabled/error badge contrast < 4.5`);
    assert.ok(contrastRatio(get('--info-fg'), get('--info-bg')) >= 4.5, `${themeName} info/creator badge contrast < 4.5`);
    assert.ok(contrastRatio(get('--role-admin-fg'), get('--role-admin-bg')) >= 4.5, `${themeName} role-admin badge contrast < 4.5`);
  }

  assert.match(html, /button,\s*\.btn\s*\{[^}]*background:\s*var\(--brand-bg\)/);
  assert.match(html, /header \.instance-meta\s*\{[^}]*color:\s*var\(--text-muted\)/);
  assert.match(html, /\.badge\.role-admin\s*\{[^}]*background:\s*var\(--role-admin-bg\);\s*color:\s*var\(--role-admin-fg\)/);
  assert.match(html, /\.badge\.disabled\s*\{[^}]*background:\s*var\(--bad-bg\);\s*color:\s*var\(--bad-fg\)/);
  assert.match(html, /\.upd-dash\s*\{[^}]*color:\s*var\(--text-muted\)/);
  assert.match(html, /\.list-pager \.disabled\s*\{[^}]*color:\s*var\(--text-muted\)/);

  // Dark-mode surface regression: Network detail, directory, cards, and form controls
  // must use Fluent 2 theme variables rather than hardcoded light surfaces (#fff / #f7f8fa)
  // that break dark-mode text contrast (1:1 white-on-white).
  assert.match(html, /#network-detail\s*\{[^}]*background:\s*var\(--bg-elev\);[^}]*color:\s*var\(--text\)/);
  assert.match(html, /#network-directory\s*\{[^}]*background:\s*var\(--bg\)/);
  assert.match(html, /\.network-bot-card\s*\{[^}]*background:\s*var\(--bg-elev\);[^}]*color:\s*var\(--text\)/);
  assert.match(html, /\.network-related\s*\{[^}]*background:\s*var\(--bg-elev\);[^}]*color:\s*var\(--text\)/);
  assert.match(html, /\.network-card-editor select\s*\{[^}]*background:\s*var\(--bg-elev\);[^}]*color:\s*var\(--text\)/);
  const styleBlock = html.match(/<style>([\s\S]*?)<\/style>/)?.[1] ?? '';
  const rulesOnly = styleBlock
    .replace(/:root\s*\{[^}]*\}/g, '')
    .replace(/@media\s*\(prefers-color-scheme:\s*dark\)\s*\{[\s\S]*?\}\s*\}/g, '')
    .replace(/:root\[data-theme="dark"\]\s*\{[^}]*\}/g, '');
  assert.doesNotMatch(rulesOnly, /background:\s*#(?:fff(?:fff)?|f6f8fa|f7f8fa|fafbfc|fbfcfd)\b/i,
    'Portal CSS rules outside theme token blocks must not hardcode light backgrounds that fail in Dark mode');
  const regHtml = renderRegisterForm({ session, role: 'admin', publicBaseUrl: 'https://relay.example.test', presets: [] });
  assert.match(regHtml, /\.preset-group\s*\{[^}]*background:\s*var\(--bg-elev\);[^}]*color:\s*var\(--text\)/);
});

test('inline links inside body/help/flash/handbook blocks are underlined (WCAG 1.4.1)', () => {
  const html = shell('Links', session, '', { isAdmin: true, role: 'admin' });
  assert.match(html, /\.help a:not\(\.btn\),[\s\S]*?\.flash a:not\(\.btn\),[\s\S]*?\.hb-edition a\s*\{[^}]*text-decoration:\s*underline/);
  const { book, revision } = loadHandbook();
  const hb = handbookBody(book, revision);
  assert.match(hb, /\.hb-edition a\{[^}]*text-decoration:underline/);
});

test('network SVG bot nodes and Directory cards avoid label-content-name-mismatch (WCAG 2.5.3)', () => {
  const html = renderPortalNetwork({
    session,
    role: 'admin',
    isAdmin: true,
    view: {
      ownedBots: [sampleBot],
      bots: [
        { botId: sampleBot.botAppId, displayName: 'Atlas', owned: true, managedHere: true, connection: 'online', scopeIds: ['s1'] },
        { botId: '55555555-5555-4555-8555-555555555555', displayName: 'Cedar', owned: false, managedHere: false, connection: 'unknown', scopeIds: ['s1'] },
      ],
      scopes: [{ scopeId: 's1', displayName: 'Automation', kind: 'channel', sourceBotId: sampleBot.botAppId, reportedAt: '2026-12-16T00:00:00Z', current: true }],
      warnings: [],
    },
  });

  const dataMarker = '<script id="network-data" type="application/json">';
  const dataStart = html.indexOf(dataMarker);
  assert.ok(dataStart >= 0, 'missing #network-data element');
  const dataEnd = html.indexOf('</script>', dataStart + dataMarker.length);
  assert.ok(dataEnd > dataStart);
  const dataJson = html.slice(dataStart + dataMarker.length, dataEnd);
  const scriptOpen = html.indexOf('<script>', dataEnd);
  assert.ok(scriptOpen > dataEnd, 'missing network inline script');
  const scriptClose = html.indexOf('</script>', scriptOpen + '<script>'.length);
  assert.ok(scriptClose > scriptOpen);
  const networkScript = html.slice(scriptOpen + '<script>'.length, scriptClose);
  assert.ok(networkScript.includes("document.getElementById('network-data')"));

  const elements = new Map();
  const makeEl = (id) => {
    const el = {
      id, innerHTML: '', textContent: '', hidden: false, value: '',
      dataset: {},
      classList: { toggle() {}, add() {}, remove() {} },
      setAttribute() {}, getAttribute() { return ''; },
      addEventListener() {}, append() {}, appendChild() {}, replaceChildren() {},
      querySelector() { return { textContent: '' }; },
      querySelectorAll() { return []; },
      focus() {},
    };
    elements.set(id, el);
    return el;
  };
  for (const id of ['network-graph', 'network-graph-wrap', 'network-directory', 'network-detail', 'network-no-results', 'network-search', 'network-scope', 'network-availability', 'network-status', 'network-zoom-out', 'network-fit', 'network-zoom-in', 'network-clear']) {
    makeEl(id);
  }
  elements.set('network-data', { textContent: dataJson });

  runInNewContext(networkScript, {
    document: {
      getElementById: id => elements.get(id) ?? null,
      querySelectorAll: () => [],
      createElement: () => makeEl('tmp'),
      addEventListener() {},
    },
    window: { location: { href: 'https://relay.example.test/portal?tab=network', search: '?tab=network' }, history: { replaceState() {} }, addEventListener() {} },
    history: { replaceState() {} },
    location: { href: 'https://relay.example.test/portal?tab=network', search: '?tab=network' },
    matchMedia: () => ({ matches: false }),
    URL, URLSearchParams, Set, Map, Math, JSON, Date, Array, Object, String, Number, Boolean, CSS: { escape: s => s },
  });

  const graphHtml = elements.get('network-graph').innerHTML;
  const botNodes = [...graphHtml.matchAll(/<g class="network-node bot[^"]*"[^>]*aria-label="([^"]+)"[^>]*>([\s\S]*?)<\/g><title>[\s\S]*?<\/title><\/g>/g)];
  assert.equal(botNodes.length, 2);
  for (const [, ariaLabel, inner] of botNodes) {
    assert.ok(inner.includes('class="network-topology-avatar" data-initial="'), 'avatar initial should render via CSS data-initial');
    const [beforePresence, presencePart = ''] = inner.split('<g class="network-graph-presence');
    assert.doesNotMatch(beforePresence, /<text\b/i, 'bot node must not render a decorative <text> initial outside presence');
    const labelText = beforePresence.match(/class="network-topology-label">([^<]*)<\/div>/)?.[1] ?? '';
    const presenceText = presencePart.match(/<text[^>]*>([^<]*)<\/text>/)?.[1] ?? '';
    assert.ok(labelText && presenceText, 'bot node must expose visible label and presence text');
    assert.ok(beforePresence.endsWith('</foreignObject> '), 'space between name and presence preserves word boundary');
    const visibleText = `${labelText} ${presenceText}`.replace(/\s+/g, ' ').trim().toLowerCase();
    const normalizedAcc = ariaLabel.replace(/[^\p{L}\p{N}\s]+/gu, ' ').replace(/\s+/g, ' ').trim().toLowerCase();
    assert.ok(normalizedAcc.includes(visibleText), `visible "${visibleText}" must be contained in aria-label "${normalizedAcc}"`);
  }

  const dirHtml = elements.get('network-directory').innerHTML;
  assert.doesNotMatch(dirHtml, /<button[^>]*class="network-bot-card"[^>]*aria-label=/, 'directory bot cards must not override visible text with mismatched aria-label');
});

test('manifest editor role="tablist" contains only role="tab" children and /portal/register has no broken tablist', () => {
  const editorHtml = renderManifestEditor(session);
  const tablistMatch = editorHtml.match(/<div[^>]*role="tablist"[^>]*>([\s\S]*?)<\/div>/);
  assert.ok(tablistMatch, 'manifest editor must render role="tablist"');
  assert.doesNotMatch(tablistMatch[1], /id="selected-summary"/, '#selected-summary must sit outside role="tablist"');
  assert.equal((tablistMatch[1].match(/role="tab"/g) ?? []).length, 2);
  assert.equal((tablistMatch[1].match(/aria-controls="editor-host"/g) ?? []).length, 2);

  const registerHtml = renderRegisterForm({ session, role: 'admin', publicBaseUrl: 'https://relay.example.test', presets: [] });
  assert.doesNotMatch(registerHtml, /role="tablist"/, '/portal/register must not render a broken subtabs tablist');

  const emptyBotsHtml = renderBotsList({ session, myBots: [], canCreate: true, showNetwork: true, isAdmin: false, role: 'creator' });
  assert.match(emptyBotsHtml, /class="card portal-empty"/);
  assert.match(emptyBotsHtml, /class="portal-empty-steps"/);
  assert.equal((emptyBotsHtml.match(/<h1\b/gi) ?? []).length, 1);

  const detailHtml = renderBotDetail({
    session, bot: sampleBot, isOwner: true, canDeprovision: true, isAdmin: false, role: 'creator', connection: null,
  });
  assert.match(detailHtml, /class="steps portal-steps"/);
  assert.match(detailHtml, /data-cf="cf-tpl-zip"/);
});

test('Portal header Light/Dark theme toggle buttons use flex centering and 6px gap across shared headers', () => {
  const { book, revision } = loadHandbook();
  const list = {
    q: '', sort: 'createdAt', order: 'desc', page: 1, pageSize: 25, total: 1,
    sortOptions: [{ value: 'createdAt', label: 'Created' }],
  };
  const sharedHeaderPages = [
    ['/portal/', renderBotsList({ session, myBots: [sampleBot], canCreate: true, showNetwork: true, isAdmin: true, role: 'admin' })],
    ['/portal/bots/:id', renderBotDetail({ session, bot: sampleBot, isOwner: true, canDeprovision: true, isAdmin: true, role: 'admin', connection: null })],
    ['/portal?tab=network', renderPortalNetwork({ session, role: 'admin', isAdmin: true, view: { ownedBots: [sampleBot], bots: [], scopes: [], warnings: [] } })],
    ['/portal/guides', shell('Twin handbook', session, handbookBody(book, revision), { isAdmin: true, role: 'admin', section: 'handbook' })],
    ['/portal/admin/bots', renderAdminBots({ session, bots: [sampleBot], fleetConnections: {}, list })],
  ];

  for (const [route, html] of sharedHeaderPages) {
    const header = html.match(/<header class="owner-head">[\s\S]*?<\/header>/)?.[0];
    assert.ok(header, `${route} must render shared .owner-head header`);
    assert.match(header, /<div class="themes"[^>]*>[\s\S]*?<button[^>]*data-theme="light"[^>]*><svg class="glyph"[\s\S]*?<\/svg><span>Light<\/span><\/button>[\s\S]*?<button[^>]*data-theme="dark"[^>]*><svg class="glyph"[\s\S]*?<\/svg><span>Dark<\/span><\/button>/, `${route} must render Light/Dark theme toggle markup`);

    const inlineBlockIdx = html.indexOf('button, .btn {');
    const themeRuleMatch = html.match(/\.owner-head \.themes button(?:,\s*\.owner-head \.profile)?\s*\{([^}]*)\}/);
    assert.ok(inlineBlockIdx >= 0 && themeRuleMatch && themeRuleMatch.index > inlineBlockIdx, `${route} .owner-head .themes button rule must appear after base button rule`);
    const decls = themeRuleMatch[1];
    assert.match(decls, /display\s*:\s*(?:inline-)?flex\b/, `${route} theme button must override display:inline-block with flex/inline-flex`);
    assert.match(decls, /align-items\s*:\s*center\b/, `${route} theme button must vertically center icon and label`);
    assert.match(decls, /justify-content\s*:\s*center\b/, `${route} theme button must horizontally center icon-only and labeled states`);
    assert.match(decls, /gap\s*:\s*6px\b/, `${route} theme button must preserve 6px icon-label gap`);
    assert.match(decls, /min-height\s*:\s*30px\b/, `${route} theme button must preserve 30px min-height`);

    const narrow1100 = html.match(/@media\(max-width:1100px\)\s*\{([\s\S]*?)\n\}/)?.[1] ?? '';
    assert.match(narrow1100, /\.owner-head \.themes button span\s*\{\s*display\s*:\s*none\s*\}/, `${route} must hide theme button text label at <=1100px`);
    assert.doesNotMatch(narrow1100, /\.owner-head \.themes button\s*\{[^}]*display\s*:\s*inline-block/, `${route} must not reset theme button display at <=1100px`);

    const narrow760 = html.match(/@media\(max-width:760px\)\s*\{([\s\S]*?)\n\}/)?.[1] ?? '';
    assert.match(narrow760, /\.owner-head \.themes button\s*\{\s*padding\s*:\s*6px\s*\}/, `${route} must keep compact 6px padding at <=760px`);
    assert.doesNotMatch(narrow760, /\.owner-head \.themes button\s*\{[^}]*display\s*:\s*inline-block/, `${route} must not reset theme button display at <=760px`);
  }
});
