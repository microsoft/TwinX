// Copyright (c) Microsoft Corporation.
// Licensed under the MIT License.

import assert from 'node:assert/strict';
import test from 'node:test';
import vm from 'node:vm';
import express from 'express';
import { buildPortalRouter } from '../dist/portal/routes.js';
import { renderBotsList } from '../dist/portal/pages.js';
import { workspaceScript } from '../dist/portal/bot-workspace.js';

function makeBotRecord(id, displayName, ownerOid = 'owner-1', createdAt = 1_700_000_000_000) {
  return {
    botAppId: id,
    displayName,
    ownerOid,
    ownerUpn: `${ownerOid}@example.com`,
    status: 'active',
    adminEnabled: true,
    createdAt,
    revision: 'rev-1',
    presenceNotificationsEnabled: false,
  };
}

/** Minimal Trusted-Types-free DOM harness to execute real workspaceScript deterministically. */
function createDomHarness({ bots, initialFilter = '', initialSearch = '', initialView = 'list' }) {
  const attrsOf = (el) => el._attrs;
  class FakeNode {
    constructor(tagName) {
      this.tagName = tagName ? tagName.toUpperCase() : '#text';
      this.children = [];
      this.parentElement = null;
      this.parentNode = null;
      this._attrs = new Map();
      this.dataset = new Proxy({}, {
        get: (_t, prop) => {
          const attr = 'data-' + String(prop).replace(/[A-Z]/g, (m) => '-' + m.toLowerCase());
          return this._attrs.get(attr);
        },
        set: (_t, prop, val) => {
          const attr = 'data-' + String(prop).replace(/[A-Z]/g, (m) => '-' + m.toLowerCase());
          this._attrs.set(attr, String(val));
          return true;
        },
      });
      this.hidden = false;
      this.value = '';
      this._text = '';
      this._listeners = new Map();
    }
    get className() { return this._attrs.get('class') || ''; }
    set className(v) { this._attrs.set('class', String(v)); }
    get textContent() {
      if (this.tagName === '#text') return this._text;
      if (this.children.length === 0) return this._text;
      return this.children.map((c) => c.textContent).join('');
    }
    set textContent(v) {
      this.children = [];
      this._text = String(v);
    }
    setAttribute(k, v) {
      this._attrs.set(k, String(v));
      if (k === 'hidden') this.hidden = true;
    }
    getAttribute(k) { return this._attrs.has(k) ? this._attrs.get(k) : null; }
    removeAttribute(k) {
      this._attrs.delete(k);
      if (k === 'hidden') this.hidden = false;
    }
    appendChild(child) {
      if (child.parentNode) {
        const idx = child.parentNode.children.indexOf(child);
        if (idx >= 0) child.parentNode.children.splice(idx, 1);
      }
      child.parentNode = this;
      child.parentElement = this;
      this.children.push(child);
      return child;
    }
    append(...nodes) { for (const n of nodes) this.appendChild(n); }
    prepend(...nodes) {
      for (let i = nodes.length - 1; i >= 0; i--) {
        const child = nodes[i];
        if (child.parentNode) {
          const idx = child.parentNode.children.indexOf(child);
          if (idx >= 0) child.parentNode.children.splice(idx, 1);
        }
        child.parentNode = this;
        child.parentElement = this;
        this.children.unshift(child);
      }
    }
    replaceChildren(...nodes) {
      this.children = [];
      this._text = '';
      for (const n of nodes) this.appendChild(n);
    }
    remove() {
      if (!this.parentNode) return;
      const idx = this.parentNode.children.indexOf(this);
      if (idx >= 0) this.parentNode.children.splice(idx, 1);
      this.parentNode = null;
      this.parentElement = null;
    }
    addEventListener(type, fn) {
      if (!this._listeners.has(type)) this._listeners.set(type, []);
      this._listeners.get(type).push(fn);
    }
    dispatch(type, event = {}) {
      for (const fn of this._listeners.get(type) ?? []) fn(event);
    }
    click() { this.dispatch('click', { target: this }); }
    focus() {}
    contains(other) {
      let cur = other;
      while (cur) { if (cur === this) return true; cur = cur.parentNode; }
      return false;
    }
    matchesSimple(sel) {
      const s = sel.trim();
      if (!s) return false;
      const parts = s.match(/(?:^[a-z0-9-]+|\.[a-z0-9_-]+|\[[^\]]+\])/gi) || [];
      if (parts.join('') !== s) return false;
      for (const part of parts) {
        if (part.startsWith('.')) {
          const cls = this.className.split(/\s+/).filter(Boolean);
          if (!cls.includes(part.slice(1))) return false;
        } else if (part.startsWith('[')) {
          const inner = part.slice(1, -1);
          const eqIdx = inner.indexOf('=');
          if (eqIdx < 0) {
            if (!attrsOf(this).has(inner)) return false;
          } else {
            const key = inner.slice(0, eqIdx);
            const expected = inner.slice(eqIdx + 1).replace(/^["']|["']$/g, '');
            if (attrsOf(this).get(key) !== expected) return false;
          }
        } else {
          if (this.tagName !== part.toUpperCase()) return false;
        }
      }
      return true;
    }
    matchesChain(chain) {
      const tokens = chain.trim().split(/\s+/);
      if (!this.matchesSimple(tokens[tokens.length - 1])) return false;
      let cur = this.parentElement;
      for (let i = tokens.length - 2; i >= 0; i--) {
        while (cur && !cur.matchesSimple(tokens[i])) cur = cur.parentElement;
        if (!cur) return false;
        cur = cur.parentElement;
      }
      return true;
    }
    querySelectorAll(selector) {
      const groups = selector.split(',').map((g) => g.trim()).filter(Boolean);
      const out = [];
      const walk = (node) => {
        for (const child of node.children) {
          if (child.tagName !== '#text' && groups.some((g) => child.matchesChain(g))) out.push(child);
          walk(child);
        }
      };
      walk(this);
      return out;
    }
    querySelector(selector) { return this.querySelectorAll(selector)[0] ?? null; }
  }

  const root = new FakeNode('div');
  const ui = root.appendChild(new FakeNode('div'));
  ui.className = 'bot-workspace';

  const listEl = ui.appendChild(new FakeNode('div'));
  listEl.className = 'bot-list';
  listEl.dataset.view = initialView;
  listEl.dataset.botsRefreshUrl = '/portal/api/bots';

  const statusEl = listEl.appendChild(new FakeNode('div'));
  statusEl.className = 'bots-refresh-status';
  statusEl.setAttribute('data-bots-refresh-status', '');
  statusEl.hidden = true;

  const filtersWrap = listEl.appendChild(new FakeNode('div'));
  filtersWrap.className = 'bot-filters';
  for (const key of ['', 'online', 'offline', 'new']) {
    const btn = filtersWrap.appendChild(new FakeNode('button'));
    btn.setAttribute('data-status-filter', key);
    btn.setAttribute('aria-pressed', String(key === initialFilter));
    const countSpan = btn.appendChild(new FakeNode('span'));
    countSpan.setAttribute('data-filter-count', '');
    countSpan.textContent = '0';
  }

  const searchWrap = listEl.appendChild(new FakeNode('label'));
  searchWrap.className = 'bot-search';
  const searchInput = searchWrap.appendChild(new FakeNode('input'));
  searchInput.value = initialSearch;

  const viewWrap = listEl.appendChild(new FakeNode('div'));
  viewWrap.className = 'view-switch';
  for (const mode of ['list', 'cards']) {
    const vb = viewWrap.appendChild(new FakeNode('button'));
    vb.setAttribute('data-bots-view', mode);
    vb.setAttribute('aria-pressed', String(mode === initialView));
  }

  const cardsWrap = listEl.appendChild(new FakeNode('div'));
  cardsWrap.className = 'bot-cards';
  const table = listEl.appendChild(new FakeNode('table'));
  table.className = 'owner-bots';
  const tbody = table.appendChild(new FakeNode('tbody'));

  for (const b of bots) {
    const state = b.online ? 'online' : (b.lastSeenAt ? 'offline' : 'new');
    const card = cardsWrap.appendChild(new FakeNode('article'));
    card.className = 'bot-card';
    card.dataset.botId = b.botAppId;
    card.dataset.botName = b.displayName;
    card.dataset.rosterItem = state;
    card.dataset.created = String(b.createdAt ?? 1);
    card.dataset.search = `${b.displayName} ${b.machineName ?? ''}`;
    const sub = card.appendChild(new FakeNode('div'));
    sub.className = 'bot-card-sub';
    const cBadge = sub.appendChild(new FakeNode('span'));
    cBadge.className = `agent-state ${state}`;
    cBadge.textContent = state === 'online' ? 'Online' : state === 'offline' ? 'Offline' : 'Not connected';
    const cAction = card.appendChild(new FakeNode('a'));
    cAction.className = `bot-card-action ${state}`;
    cAction.setAttribute('href', b.online ? `/portal/bots/${b.botAppId}` : `/portal/bots/${b.botAppId}#connection-setup`);

    const tr = tbody.appendChild(new FakeNode('tr'));
    tr.dataset.botId = b.botAppId;
    tr.dataset.botName = b.displayName;
    tr.dataset.rosterItem = state;
    tr.dataset.created = String(b.createdAt ?? 1);
    tr.dataset.search = `${b.displayName} ${b.machineName ?? ''}`;
    tr.appendChild(new FakeNode('td')); // col 0: name
    tr.appendChild(new FakeNode('td')); // col 1: status
    const tdAgent = tr.appendChild(new FakeNode('td')); // col 2: local agent
    const rBadge = tdAgent.appendChild(new FakeNode('span'));
    rBadge.className = `agent-state ${state}`;
    rBadge.textContent = state === 'online' ? 'Online' : state === 'offline' ? 'Offline' : 'Not connected';
    if (b.machineName) {
      const mSub = tdAgent.appendChild(new FakeNode('div'));
      mSub.className = 'cell-sub';
      mSub.textContent = b.machineName;
    }
    const tdVersion = tr.appendChild(new FakeNode('td')); // col 3: version / 4s update cell
    const updMarker = tdVersion.appendChild(new FakeNode('span'));
    updMarker.className = 'upd upd-updating';
    updMarker.textContent = 'updating...';
    tr.appendChild(new FakeNode('td')); // col 4: created
    const tdActions = tr.appendChild(new FakeNode('td')); // col 5: actions
    tdActions.className = 'col-actions';
    const actionsDiv = tdActions.appendChild(new FakeNode('div'));
    actionsDiv.className = 'actions';
    if (!b.online) {
      const rAction = actionsDiv.appendChild(new FakeNode('a'));
      rAction.className = 'setup-link';
      rAction.setAttribute('href', `/portal/bots/${b.botAppId}#connection-setup`);
    }
    const downloadBtn = actionsDiv.appendChild(new FakeNode('a'));
    downloadBtn.className = 'row-icon-btn';
    downloadBtn.setAttribute('href', `/portal/bots/${b.botAppId}/teams-zip`);
    const bell = actionsDiv.appendChild(new FakeNode('label'));
    bell.className = 'presence-bell';
    bell.textContent = 'bell';
  }

  // Deterministic fake clock + timers
  let nowMs = 1_700_000_000_000;
  let nextTimerId = 1;
  const timers = new Map();
  const fakeSetTimeout = (fn, ms) => {
    const id = nextTimerId++;
    timers.set(id, { fn, due: nowMs + Math.max(0, Number(ms) || 0), delay: Number(ms) || 0 });
    return id;
  };
  const fakeClearTimeout = (id) => { timers.delete(id); };
  const advanceBy = async (ms) => {
    const target = nowMs + ms;
    while (true) {
      let earliest = null;
      for (const [id, t] of timers.entries()) {
        if (t.due <= target && (!earliest || t.due < earliest.due)) earliest = { id, ...t };
      }
      if (!earliest) break;
      timers.delete(earliest.id);
      nowMs = earliest.due;
      earliest.fn();
      for (let i = 0; i < 8; i++) await Promise.resolve();
      await new Promise((r) => setImmediate(r));
    }
    nowMs = target;
  };

  const docListeners = new Map();
  const winListeners = new Map();
  let reloaded = false;
  const document = {
    hidden: false,
    querySelector: (s) => root.querySelector(s),
    querySelectorAll: (s) => root.querySelectorAll(s),
    createElement: (tag) => new FakeNode(tag),
    createElementNS: (_ns, tag) => new FakeNode(tag),
    createTextNode: (t) => { const n = new FakeNode(null); n._text = String(t); return n; },
    addEventListener: (type, fn) => {
      if (!docListeners.has(type)) docListeners.set(type, []);
      docListeners.get(type).push(fn);
    },
    dispatch: (type) => { for (const fn of docListeners.get(type) ?? []) fn({}); },
  };
  const window = {
    location: { reload: () => { reloaded = true; } },
    addEventListener: (type, fn) => {
      if (!winListeners.has(type)) winListeners.set(type, []);
      winListeners.get(type).push(fn);
    },
    dispatch: (type) => { for (const fn of winListeners.get(type) ?? []) fn({}); },
  };
  const storage = new Map([['twin.portal.botsView', initialView]]);
  const localStorage = {
    getItem: (k) => storage.get(k) ?? null,
    setItem: (k, v) => storage.set(k, String(v)),
  };

  return {
    ui, listEl, statusEl, searchInput, document, window, timers,
    get reloaded() { return reloaded; },
    get nowMs() { return nowMs; },
    setNowMs(v) { nowMs = v; },
    advanceBy,
    run(fetchImpl) {
      const FakeDate = class extends Date {
        constructor(...args) { super(...(args.length ? args : [nowMs])); }
        static now() { return nowMs; }
      };
      vm.runInNewContext(`(() => { ${workspaceScript} })();`, {
        document,
        window,
        localStorage,
        fetch: fetchImpl,
        AbortController,
        setTimeout: fakeSetTimeout,
        clearTimeout: fakeClearTimeout,
        Date: FakeDate,
        encodeURIComponent,
        console,
      });
    },
  };
}

test('GET /portal/api/bots returns backward-compatible lastSeenAt and connectedSince with no-store, owner scoping, and offset validation', async (t) => {
  const bots = [
    makeBotRecord('bot-online', 'Alpha', 'owner-1'),
    makeBotRecord('bot-offline', 'Beta', 'owner-1'),
    makeBotRecord('bot-new', 'Gamma', 'owner-1'),
    makeBotRecord('bot-other', 'OtherOwner', 'owner-2'),
  ];
  const conns = {
    'bot-online': { connected: true, connectedSince: 1_700_000_010_000, lastSeenAt: 1_700_000_050_000, machineName: 'WIN-A', ownerUpn: 'owner-1@example.com' },
    'bot-offline': { connected: false, connectedSince: null, lastSeenAt: 1_700_000_020_000, machineName: 'WIN-B', ownerUpn: 'owner-1@example.com' },
    'bot-new': { connected: false, connectedSince: null, machineName: null, ownerUpn: null },
  };
  let authenticated = true;
  const auth = {
    requireSession: (req, res, next) => {
      if (!authenticated) { res.status(401).send('not authenticated'); return; }
      req.session = { oid: 'owner-1', upn: 'owner1@example.com', name: 'Owner', exp: Date.now() + 60_000, csrfToken: 'tok' };
      next();
    },
    getSession: () => null,
    mountAuthRoutes: () => {},
    requireCsrf: (_req, _res, next) => next(),
  };
  const app = express();
  app.use('/portal', buildPortalRouter({
    cfg: {
      port: 0,
      tenantId: '11111111-1111-4111-8111-111111111111',
      appRegClientId: '33333333-3333-4333-8333-333333333333',
      twinScope: 'twin.connect',
      publicBaseUrl: 'https://relay.example.test',
      azureSubscriptionId: '22222222-2222-4222-8222-222222222222',
      azureResourceGroup: 'rg-test',
      azureRegion: 'eastus2',
      runningOnAzure: false,
      registryDbPath: 'registry.json',
      cookieSecret: 'test-secret',
      uamiClientId: '',
      admins: [],
      creatorBootstrap: [],
      settingsPath: 'portal-settings.json',
      offlineNotice: true,
    },
    repo: {
      listByOwnerOid: (oid) => bots.filter((b) => b.ownerOid === oid),
      listAll: () => bots,
      listActive: () => bots,
      getByBotAppId: (id) => bots.find((b) => b.botAppId === id),
      reload: async () => {},
      refreshOwnerOnSignIn: async () => {},
    },
    settings: { get: () => ({ allowedCreators: [], dbAdmins: [], networkUsers: [] }) },
    adminSettings: { getCached: () => ({ presenceNotificationsEnabled: false }), reload: async () => ({ presenceNotificationsEnabled: false }) },
    users: { upsertSignIn: async () => {}, listAll: () => [] },
    notes: { reload: async () => {}, recentPublished: () => [], list: () => [], get: () => null },
    authFactory: () => auth,
    onRegistryChange: () => {},
    getConnectionInfo: (id) => conns[id] ?? { connected: false, connectedSince: null, ownerUpn: null, machineName: null },
    kickBot: () => false,
    sendCommand: () => false,
  }));
  const server = await new Promise((resolve) => {
    const s = app.listen(0, '127.0.0.1', () => resolve(s));
  });
  t.after(() => new Promise((resolve) => server.close(resolve)));

  const port = server.address().port;
  const res = await fetch(`http://127.0.0.1:${port}/portal/api/bots`);
  assert.equal(res.status, 200);
  assert.equal(res.headers.get('cache-control'), 'no-store');
  const body = await res.json();
  assert.equal(body.bots.length, 3, 'must only return bots owned by session.oid');
  assert.equal(body.nextOffset, null);
  const byId = Object.fromEntries(body.bots.map((b) => [b.botAppId, b]));

  assert.equal(byId['bot-online'].online, true);
  assert.equal(byId['bot-online'].connectedSince, 1_700_000_010_000);
  assert.equal(byId['bot-online'].lastSeenAt, 1_700_000_050_000);

  assert.equal(byId['bot-offline'].online, false);
  assert.equal(byId['bot-offline'].connectedSince, null);
  assert.equal(byId['bot-offline'].lastSeenAt, 1_700_000_020_000);

  assert.equal(byId['bot-new'].online, false);
  assert.equal(byId['bot-new'].connectedSince, null);
  assert.equal(byId['bot-new'].lastSeenAt, null);

  const badOffset = await fetch(`http://127.0.0.1:${port}/portal/api/bots?offset=-1`);
  assert.equal(badOffset.status, 400);

  authenticated = false;
  const unauth = await fetch(`http://127.0.0.1:${port}/portal/api/bots`);
  assert.equal(unauth.status, 401);
});

test('renderBotsList emits auto-refresh attributes on live page and omits them when disableAutoRefresh is true', () => {
  const session = { oid: 'owner-1', upn: 'o@example.com', name: 'Owner', exp: Date.now() + 60_000, csrfToken: 'tok' };
  const bot = makeBotRecord('bot-1', 'My Bot');
  const liveHtml = renderBotsList({
    session,
    myBots: [bot],
    myBotsConnections: { 'bot-1': { connected: true, connectedSince: Date.now() - 120_000, lastSeenAt: Date.now(), ownerUpn: 'o@example.com' } },
    canCreate: true,
    isAdmin: false,
    role: 'creator',
  });
  assert.match(liveHtml, /data-bots-refresh-url="\/portal\/api\/bots"/);
  assert.match(liveHtml, /data-bots-refresh-status[^>]*hidden/);
  assert.match(liveHtml, /data-bot-id="bot-1"/);
  assert.match(liveHtml, /data-filter-count/);

  const previewHtml = renderBotsList({
    session,
    myBots: [bot],
    myBotsConnections: {},
    canCreate: false,
    isAdmin: false,
    role: 'viewer',
    disableAutoRefresh: true,
  });
  assert.doesNotMatch(previewHtml, /data-bots-refresh-url=/);
});

test('Bots adaptive poller preserves Online/Offline/Not connected fidelity, OSS links, active filter/view, and 4s update cell', async () => {
  const harness = createDomHarness({
    bots: [
      { botAppId: 'b1', displayName: 'Alpha', online: false, lastSeenAt: null, machineName: null },
      { botAppId: 'b2', displayName: 'Beta', online: true, lastSeenAt: 1_699_999_900_000, machineName: 'HOST-1' },
      { botAppId: 'b3', displayName: 'Gamma', online: false, lastSeenAt: 1_699_999_800_000, machineName: 'HOST-2' },
    ],
    initialFilter: 'online',
    initialView: 'cards',
  });

  const calls = [];
  const responseBots = [
    // b1 stays Not connected (lastSeenAt: null)
    { botAppId: 'b1', displayName: 'Alpha', online: false, connectedSince: null, lastSeenAt: null, machineName: null },
    // b2 goes Offline (lastSeenAt retained)
    { botAppId: 'b2', displayName: 'Beta', online: false, connectedSince: null, lastSeenAt: 1_700_000_005_000, machineName: 'HOST-1' },
    // b3 comes Online with connectedSince 2m ago
    { botAppId: 'b3', displayName: 'Gamma', online: true, connectedSince: 1_700_000_015_000 - 120_000, lastSeenAt: 1_700_000_015_000, machineName: 'HOST-3' },
  ];

  harness.run(async (url, opts) => {
    calls.push({ url, opts, at: harness.nowMs });
    return { ok: true, status: 200, json: async () => ({ bots: responseBots, nextOffset: null }) };
  });

  // No immediate fetch on load; first poll at 15s
  assert.equal(calls.length, 0);
  await harness.advanceBy(15_000);
  assert.equal(calls.length, 1);
  assert.equal(calls[0].opts.cache, 'no-store');
  assert.equal(calls[0].opts.credentials, 'same-origin');

  const row1 = harness.ui.querySelector('tr[data-bot-id="b1"]');
  const row2 = harness.ui.querySelector('tr[data-bot-id="b2"]');
  const row3 = harness.ui.querySelector('tr[data-bot-id="b3"]');
  const card3 = harness.ui.querySelector('article[data-bot-id="b3"]');

  // Status fidelity: Not connected vs Offline vs Online with uptime (and OSS Bot details / Setup guide links)
  assert.equal(row1.dataset.rosterItem, 'new');
  assert.equal(row1.querySelector('.agent-state').textContent, 'Not connected');
  assert.equal(row2.dataset.rosterItem, 'offline');
  assert.equal(row2.querySelector('.agent-state').textContent, 'Offline');
  assert.equal(row3.dataset.rosterItem, 'online');
  assert.equal(row3.querySelector('.agent-state').textContent, 'Online · 2m');
  assert.equal(card3.querySelector('.agent-state').textContent, 'Online · 2m');
  assert.equal(card3.querySelector('.bot-card-action').getAttribute('href'), '/portal/bots/b3');
  assert.equal(card3.querySelector('.bot-card-action').textContent.trim(), 'Bot details');
  assert.equal(row3.querySelector('.actions .setup-link'), null, 'online row omits Setup guide link');
  assert.equal(row2.querySelector('.actions .setup-link').getAttribute('href'), '/portal/bots/b2#connection-setup');
  assert.equal(row2.querySelector('.actions .setup-link').textContent.trim(), 'Setup guide');
  assert.equal(row1.querySelector('.actions .setup-link').textContent.trim(), 'Set up');

  // Preserved active filter ('online'), view ('cards'), download button, presence bell, and 4s update cell
  assert.equal(harness.listEl.dataset.view, 'cards');
  assert.equal(harness.ui.querySelector('[data-status-filter="online"]').getAttribute('aria-pressed'), 'true');
  assert.equal(row1.hidden, true);
  assert.equal(row2.hidden, true);
  assert.equal(row3.hidden, false);
  assert.equal(row2.children[3].querySelector('.upd-updating').textContent, 'updating...');
  assert.ok(row2.querySelector('.row-icon-btn'), 'download button must remain untouched');
  assert.ok(row2.querySelector('.presence-bell'), 'other row actions must remain untouched');
  assert.equal(row2.querySelector('.actions').children[0].className, 'setup-link', 'inserted setup link precedes icon actions');

  // Filter counts updated
  assert.equal(harness.ui.querySelector('[data-status-filter=""] [data-filter-count]').textContent, '3');
  assert.equal(harness.ui.querySelector('[data-status-filter="online"] [data-filter-count]').textContent, '1');
  assert.equal(harness.ui.querySelector('[data-status-filter="offline"] [data-filter-count]').textContent, '1');
  assert.equal(harness.ui.querySelector('[data-status-filter="new"] [data-filter-count]').textContent, '1');

  // Adaptive relaxation: 2 consecutive unchanged polls -> interval relaxes from 15s to 30s
  await harness.advanceBy(15_000); // unchanged #1 -> still 15s
  assert.equal(calls.length, 2);
  await harness.advanceBy(15_000); // unchanged #2 -> now relaxes to 30s
  assert.equal(calls.length, 3);
  await harness.advanceBy(15_000); // only 15s elapsed -> should NOT have polled yet
  assert.equal(calls.length, 3);
  await harness.advanceBy(15_000); // 30s elapsed -> polls now
  assert.equal(calls.length, 4);
});

test('Bots poller pauses when hidden, debounces visibility+focus bursts, and avoids overlapping requests', async () => {
  const harness = createDomHarness({
    bots: [{ botAppId: 'b1', displayName: 'Alpha', online: true, lastSeenAt: 1_700_000_000_000 }],
  });

  let resolvePending = null;
  let fetchCount = 0;
  harness.run(async () => {
    fetchCount++;
    return new Promise((resolve) => {
      resolvePending = () => resolve({
        ok: true,
        status: 200,
        json: async () => ({
          bots: [{ botAppId: 'b1', displayName: 'Alpha', online: true, connectedSince: 1_700_000_000_000, lastSeenAt: harness.nowMs }],
          nextOffset: null,
        }),
      });
    });
  });

  // Hide page -> zero polls even after 5 minutes
  harness.document.hidden = true;
  harness.document.dispatch('visibilitychange');
  await harness.advanceBy(300_000);
  assert.equal(fetchCount, 0);

  // Return visible + rapid window focus -> debounced into 1 single fetch after 250ms
  harness.document.hidden = false;
  harness.document.dispatch('visibilitychange');
  harness.window.dispatch('focus');
  await harness.advanceBy(249);
  assert.equal(fetchCount, 0);
  await harness.advanceBy(1);
  assert.equal(fetchCount, 1);

  // While fetch is in-flight, additional focus triggers must NOT overlap
  harness.window.dispatch('focus');
  await harness.advanceBy(500);
  assert.equal(fetchCount, 1);

  // Resolve in-flight fetch
  resolvePending();
  await Promise.resolve();
  await Promise.resolve();
  await Promise.resolve();

  // Focus again within 3s cooldown -> skipped
  harness.window.dispatch('focus');
  await harness.advanceBy(1_000);
  assert.equal(fetchCount, 1);
});

test('Bots poller retains last-known status with stale notice and exponential backoff on failure, then recovers', async () => {
  const harness = createDomHarness({
    bots: [{ botAppId: 'b1', displayName: 'Alpha', online: true, lastSeenAt: 1_700_000_000_000 }],
  });

  let mode = 'fail';
  const callTimes = [];
  harness.run(async () => {
    callTimes.push(harness.nowMs);
    if (mode === 'fail') return { ok: false, status: 503, json: async () => ({}) };
    return {
      ok: true,
      status: 200,
      json: async () => ({
        bots: [{ botAppId: 'b1', displayName: 'Alpha', online: true, connectedSince: 1_700_000_000_000, lastSeenAt: harness.nowMs }],
        nextOffset: null,
      }),
    };
  });

  // First poll at 15s fails -> stale notice shown, bot stays Online (NEVER flipped to Offline)
  await harness.advanceBy(15_000);
  assert.equal(callTimes.length, 1);
  assert.equal(harness.statusEl.hidden, false);
  assert.equal(harness.statusEl.dataset.kind, 'stale');
  assert.equal(harness.ui.querySelector('tr[data-bot-id="b1"]').dataset.rosterItem, 'online');

  // Exponential backoff: 30s -> 60s -> 120s
  await harness.advanceBy(29_999);
  assert.equal(callTimes.length, 1);
  await harness.advanceBy(1); // +30s -> failure #2
  assert.equal(callTimes.length, 2);

  await harness.advanceBy(59_999);
  assert.equal(callTimes.length, 2);
  await harness.advanceBy(1); // +60s -> failure #3
  assert.equal(callTimes.length, 3);

  mode = 'ok';
  await harness.advanceBy(120_000); // +120s -> recovers
  assert.equal(callTimes.length, 4);
  assert.equal(harness.statusEl.hidden, true);
});

test('Bots poller stops completely on 401 auth expiry, retains last-known status, and ignores later focus/visibility', async () => {
  const harness = createDomHarness({
    bots: [{ botAppId: 'b1', displayName: 'Alpha', online: true, lastSeenAt: 1_700_000_000_000 }],
  });

  let fetchCount = 0;
  harness.run(async () => {
    fetchCount++;
    return { ok: false, status: 401, json: async () => ({ error: 'not authenticated' }) };
  });

  await harness.advanceBy(15_000);
  assert.equal(fetchCount, 1);
  assert.equal(harness.statusEl.hidden, false);
  assert.equal(harness.statusEl.dataset.kind, 'auth');
  assert.equal(harness.ui.querySelector('tr[data-bot-id="b1"]').dataset.rosterItem, 'online', 'must retain last-known Online status on 401');

  // Subsequent time, visibilitychange, and focus must NOT trigger more polls
  harness.document.hidden = true;
  harness.document.dispatch('visibilitychange');
  harness.document.hidden = false;
  harness.document.dispatch('visibilitychange');
  harness.window.dispatch('focus');
  await harness.advanceBy(300_000);
  assert.equal(fetchCount, 1);

  // Clicking Reload page button triggers window.location.reload()
  harness.statusEl.querySelector('button').click();
  assert.equal(harness.reloaded, true);
});

test('Bots poller follows bounded pagination when nextOffset is returned', async () => {
  const harness = createDomHarness({
    bots: [
      { botAppId: 'b1', displayName: 'Alpha', online: false, lastSeenAt: null },
      { botAppId: 'b2', displayName: 'Beta', online: false, lastSeenAt: null },
    ],
  });

  const urls = [];
  harness.run(async (url) => {
    urls.push(url);
    if (url === '/portal/api/bots') {
      return {
        ok: true,
        status: 200,
        json: async () => ({
          bots: [{ botAppId: 'b1', displayName: 'Alpha', online: true, connectedSince: harness.nowMs, lastSeenAt: harness.nowMs }],
          nextOffset: 100,
        }),
      };
    }
    return {
      ok: true,
      status: 200,
      json: async () => ({
        bots: [{ botAppId: 'b2', displayName: 'Beta', online: false, connectedSince: null, lastSeenAt: harness.nowMs - 5000 }],
        nextOffset: null,
      }),
    };
  });

  await harness.advanceBy(15_000);
  assert.deepEqual(urls, ['/portal/api/bots', '/portal/api/bots?offset=100']);
  assert.equal(harness.ui.querySelector('tr[data-bot-id="b1"]').dataset.rosterItem, 'online');
  assert.equal(harness.ui.querySelector('tr[data-bot-id="b2"]').dataset.rosterItem, 'offline');
});

test('Bots poller aborts stalled fetch after timeout and aborts cleanly on hide without false stale notice', async () => {
  const harness = createDomHarness({
    bots: [{ botAppId: 'b1', displayName: 'Alpha', online: true, lastSeenAt: 1_700_000_000_000 }],
  });

  let fetchCount = 0;
  let stallMode = true;
  harness.run((_url, opts) => {
    fetchCount++;
    if (stallMode) {
      return new Promise((_resolve, reject) => {
        opts.signal.addEventListener('abort', () => reject(new Error('ABORTED')));
      });
    }
    return Promise.resolve({
      ok: true,
      status: 200,
      json: async () => ({
        bots: [{ botAppId: 'b1', displayName: 'Alpha', online: true, connectedSince: 1_700_000_000_000, lastSeenAt: harness.nowMs }],
        nextOffset: null,
      }),
    });
  });

  // Start first poll at 15s; hide tab while in-flight -> aborted cleanly, NO stale banner
  await harness.advanceBy(15_000);
  assert.equal(fetchCount, 1);
  harness.document.hidden = true;
  harness.document.dispatch('visibilitychange');
  await new Promise((r) => setImmediate(r));
  assert.equal(harness.statusEl.hidden, true, 'abort-on-hide must not show stale banner');

  // Return visible -> triggers poll #2 after 250ms, which stalls and hits 10s timeout -> stale banner shown
  harness.document.hidden = false;
  harness.document.dispatch('visibilitychange');
  await harness.advanceBy(250);
  assert.equal(fetchCount, 2);
  await harness.advanceBy(10_000);
  assert.equal(harness.statusEl.hidden, false);
  assert.equal(harness.statusEl.dataset.kind, 'stale');

  // Focus during 30s backoff must NOT bypass backoff
  harness.window.dispatch('focus');
  await harness.advanceBy(1_000);
  assert.equal(fetchCount, 2);

  // Explicit "Retry now" button DOES bypass backoff and recovers cleanly
  stallMode = false;
  harness.statusEl.querySelector('button').click();
  await new Promise((r) => setImmediate(r));
  assert.equal(fetchCount, 3);
  assert.equal(harness.statusEl.hidden, true);
});

test('Bots poller keeps timeout and hide-abort active through res.json() body read', async () => {
  const harness = createDomHarness({
    bots: [{ botAppId: 'b1', displayName: 'Alpha', online: true, lastSeenAt: 1_700_000_000_000 }],
  });

  let fetchCount = 0;
  let bodyStall = true;
  const signals = [];
  harness.run(async (_url, opts) => {
    fetchCount++;
    signals.push(opts.signal);
    return {
      ok: true,
      status: 200,
      json: () => {
        if (!bodyStall) {
          return Promise.resolve({
            bots: [{ botAppId: 'b1', displayName: 'Alpha', online: false, connectedSince: null, lastSeenAt: harness.nowMs - 1000 }],
            nextOffset: null,
          });
        }
        return new Promise((_resolve, reject) => {
          if (opts.signal.aborted) { reject(new Error('ABORTED')); return; }
          opts.signal.addEventListener('abort', () => reject(new Error('ABORTED')));
        });
      },
    };
  });

  // 1) Headers arrive (200) but body stalls -> hide tab aborts signal silently with NO stale banner
  await harness.advanceBy(15_000);
  assert.equal(fetchCount, 1);
  assert.equal(signals[0].aborted, false);
  harness.document.hidden = true;
  harness.document.dispatch('visibilitychange');
  await new Promise((r) => setImmediate(r));
  assert.equal(signals[0].aborted, true, 'hide must abort stalled body read');
  assert.equal(harness.statusEl.hidden, true, 'abort-on-hide during body read must not show stale banner');

  // 2) Return visible -> triggers poll #2 after 250ms; body stalls again -> 10s timeout aborts and shows stale banner + backoff
  harness.document.hidden = false;
  harness.document.dispatch('visibilitychange');
  await harness.advanceBy(250);
  assert.equal(fetchCount, 2);
  assert.equal(signals[1].aborted, false);
  await harness.advanceBy(10_000);
  assert.equal(signals[1].aborted, true, '10s timeout must abort stalled body read');
  assert.equal(harness.statusEl.hidden, false);
  assert.equal(harness.statusEl.dataset.kind, 'stale');
  assert.equal(harness.ui.querySelector('tr[data-bot-id="b1"]').dataset.rosterItem, 'online', 'must retain last-known Online status on body timeout');

  // 3) Backoff expires at +30s -> poll #3 succeeds and updates status + clears stale banner
  bodyStall = false;
  await harness.advanceBy(29_999);
  assert.equal(fetchCount, 2);
  await harness.advanceBy(1);
  assert.equal(fetchCount, 3);
  assert.equal(harness.statusEl.hidden, true);
  assert.equal(harness.ui.querySelector('tr[data-bot-id="b1"]').dataset.rosterItem, 'offline');
});
