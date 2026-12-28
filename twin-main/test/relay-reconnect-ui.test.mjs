// Copyright (c) Microsoft Corporation.
// Licensed under the MIT License.

import test from 'node:test';
import assert from 'node:assert/strict';
import { readFileSync } from 'node:fs';
import vm from 'node:vm';

const staticDir = new URL('../src/web/static/', import.meta.url);
const app = readFileSync(new URL('app.js', staticDir), 'utf8');
const html = readFileSync(new URL('index.html', staticDir), 'utf8');
const presentation = readFileSync(new URL('presentation.js', staticDir), 'utf8');
const toastSource = app.slice(app.indexOf('const PERSISTENT_TOAST_LIMIT'), app.indexOf('async function renameParent'));
const helpers = app.slice(app.indexOf('let relayReconnectPending'), app.indexOf('async function refreshStatus'));
const setStatus = app.slice(app.indexOf('function setRelayStatus'), app.indexOf('function updateLatencyPill'));
const hSource = presentation.slice(presentation.indexOf('const SAFE_HTML_TAGS'), presentation.indexOf('function fmtTs'));

test('Save & Restart reports the worker result rather than a client-side error', async () => {
  const formatter = app.match(/^function restartOutcome\(result\) \{[\s\S]*?^\}/m)?.[0] ?? '';
  const button = app.slice(app.indexOf('const saveAndRestartBtn ='), app.indexOf('const saveOnlyBtn ='));
  const toasts = [];
  const click = vm.runInNewContext(`${formatter}\n${button}\nsaveAndRestartBtn.onclick`, {
    h: (_tag, attrs) => attrs,
    saveRestartLabel: () => 'Save & Restart',
    saveContextOnly: async () => {},
    restartActiveBranch: async () => ({ hadRunningWorker: true, interrupted: [{ native: true }] }),
    showToast: (message, options) => toasts.push([message, options?.error]),
  });
  await click();
  assert.deepEqual(toasts, [[
    'Conversation instructions saved; worker(s) restarted; 1 active turn interrupted (1 native follow-up; not auto-resumed)',
    undefined,
  ]]);
});

function fixture(prefix = '') {
  const nodes = [], requests = [], toasts = [], dismissed = [], statusQueue = [];
  let clock = 0, connected = false, reconnecting = false;
  class Element {
    constructor(tag = 'div') {
      this.tag = tag;
      this.attributes = {};
      this.listeners = {};
      this.children = [];
      this.className = '';
      this.textContent = '';
      this.hidden = false;
      this.classList = {
        _set: new Set(),
        add: (...cls) => cls.forEach(c => this.classList._set.add(c)),
        remove: (...cls) => cls.forEach(c => this.classList._set.delete(c)),
        toggle: (c, force) => (force === undefined ? !this.classList._set.has(c) : force)
          ? this.classList._set.add(c)
          : this.classList._set.delete(c),
        contains: c => this.classList._set.has(c),
      };
      nodes.push(this);
    }
    setAttribute(key, value) {
      this.attributes[key] = value;
      if (key === 'hidden' || key === 'disabled') this[key] = true;
      if (key === 'class') this.className = String(value);
    }
    hasAttribute(key) { return key in this.attributes; }
    addEventListener(event, handler) { this.listeners[event] = handler; }
    appendChild(child) { this.children.push(child); return child; }
    replaceChildren(...children) {
      // Match WHATWG DOM replaceChildren: non-Node arguments (including null) stringify into text nodes.
      this.children = children.map(c => (c instanceof Element ? c : String(c)));
      const collect = node => typeof node === 'string'
        ? node
        : node.children?.length
          ? node.children.map(collect).join('')
          : (node.textContent || '');
      this.textContent = this.children.map(collect).join('');
    }
    closest() { return {}; }
  }
  const ids = Object.fromEntries([
    'status-reconnect-btn', 'status-relay', 'status-summary-relay', 'status-card',
    'status-relay-note', 'settings-relay-status', 'settings-relay-note-label', 'settings-relay-note',
  ].map(id => [id, new Element()]));
  ids['status-reconnect-btn'].setAttribute('data-relay-reconnect', '');
  const context = vm.createContext({
    Node: Element,
    document: {
      createElement: tag => new Element(tag),
      createTextNode: text => Object.assign(new Element('#text'), { textContent: String(text) }),
      getElementById: id => ids[id],
      querySelectorAll: () => nodes.filter(node => node.hasAttribute('data-relay-reconnect')),
    },
    Date: { now: () => clock },
    setTimeout: callback => { clock += 1000; callback(); },
    withBase: path => prefix + path,
    fetch: async (url, options) => {
      requests.push({ url, options });
      return { ok: true, json: async () => ({ ok: true }) };
    },
    get: async path => {
      assert.equal(path, '/api/status');
      const status = statusQueue.shift() ?? { relayConnected: connected, relayReconnecting: reconnecting, signedIn: true };
      connected = status.relayConnected;
      reconnecting = !!status.relayReconnecting;
      return status;
    },
    showToast: (message, options) => toasts.push({
      message,
      error: !!options?.error,
      persist: !!options?.persist,
      warn: !!options?.warn,
      key: options?.key ?? null,
    }),
    dismissToast: key => dismissed.push(key),
    copyToClipboard: async text => { context.copiedText = text; },
    setSettingsValue: (_, value) => { context.settingsSummary = value; },
    refreshStatus: async () => {
      context.syncRelayRecoveryState({ connected, reconnecting, relayError: null });
      context.setRelayStatus(ids['status-relay'], ids['status-summary-relay'], connected, { reconnecting });
      context.renderRelayStatusNote({ connected, reconnecting, relayError: null });
    },
  });
  vm.runInContext(hSource + helpers + setStatus, context);
  const settingsButton = context.relayReconnectButton();
  const existingButton = context.relayReconnectButton();
  return {
    context, ids, requests, toasts, dismissed, statusQueue,
    buttons: [ids['status-reconnect-btn'], settingsButton, existingButton],
  };
}

test('reconnect stays visible in both states while relay status updates live', () => {
  assert.match(html, /id="status-reconnect-btn"[^>]*data-relay-reconnect/);
  assert.doesNotMatch(html, /id="status-reconnect-btn"[^>]*\bhidden\b/);
  assert.match(app, /'Relay connection'[\s\S]*?relayPill, relayReconnectButton\(\)/);
  const f = fixture();
  assert.equal(f.ids['status-reconnect-btn'].listeners.click, f.context.reconnectRelay);
  assert.equal(f.buttons[1].listeners.click, f.context.reconnectRelay);
  f.context.setRelayStatus(f.ids['status-relay'], f.ids['status-summary-relay'], true);
  assert.equal(f.ids['status-summary-relay'].textContent, 'Connected');
  assert.ok(f.buttons.every(button => !button.hidden));
  assert.equal(f.ids['settings-relay-status'].textContent, 'connected');
  assert.equal(f.ids['settings-relay-status'].className, 'status-pill ok');
  f.context.setRelayStatus(f.ids['status-relay'], f.ids['status-summary-relay'], false);
  assert.equal(f.ids['status-summary-relay'].textContent, 'Offline');
  assert.ok(f.buttons.every(button => !button.hidden));
  assert.equal(f.ids['settings-relay-status'].textContent, 'offline');
  assert.equal(f.ids['settings-relay-status'].className, 'status-pill bad');
  f.context.syncRelayReconnectButtons(false);
  assert.ok(f.buttons.every(button => button.disabled));
  assert.ok(f.buttons.every(button => !button.hidden));
});

for (const prefix of ['', '/portal/agent/test-bot']) {
  test(`manual reconnect polls for actual connection, prevents duplicates, and preserves mount ${prefix || '/'}`, async () => {
    const f = fixture(prefix);
    f.statusQueue.push({ relayConnected: false, signedIn: true }, { relayConnected: true, signedIn: true });
    const running = f.context.reconnectRelay();
    assert.ok(f.buttons.every(button => button.disabled));
    await f.context.reconnectRelay();
    assert.equal(f.requests.length, 1);
    assert.equal(f.requests[0].url, `${prefix}/api/reconnect`);
    assert.equal(f.requests[0].options.headers.accept, 'application/json');
    assert.equal(f.requests[0].options.method, 'POST');
    assert.equal(f.toasts.length, 0, 'POST acceptance alone must not report a successful connection');
    await running;
    assert.equal(f.toasts.at(-1).message, 'Connected to relay');
    assert.ok(f.buttons.every(button => !button.disabled));
    assert.equal(f.context.settingsSummary, 'Connected');
  });
}

test('HTTP rejection and sign-in errors are surfaced and never automatically retried', async () => {
  for (const failure of ['http', 'auth']) {
    const f = fixture();
    if (failure === 'http') {
      f.context.fetch = async () => {
        f.requests.push({});
        return { ok: false, status: 403, json: async () => ({ error: 'BOT_DISABLED' }) };
      };
    } else {
      f.statusQueue.push({ relayConnected: false, signedIn: false, lastConnectError: 'sign-in required' });
    }
    await f.context.reconnectRelay();
    assert.equal(f.requests.length, 1);
    assert.equal(f.toasts.at(-1).error, true);
    assert.match(f.toasts.at(-1).message, failure === 'http' ? /BOT_DISABLED/ : /sign-in required/);
    assert.ok(f.buttons.every(button => !button.disabled));
  }
});

test('a connection that stays offline times out without another reconnect POST or false success', async () => {
  const f = fixture();
  await f.context.reconnectRelay();
  assert.equal(f.requests.length, 1);
  assert.equal(f.toasts.at(-1).error, true);
  assert.match(f.toasts.at(-1).message, /still offline after 30 seconds/);
  assert.ok(f.buttons.every(button => !button.disabled));
  assert.ok(f.toasts.every(toast => toast.message !== 'Connected to relay'));
});

test('refreshStatus fallback surfaces lastConnectError when runtime UI is not yet mounted', async () => {
  const refreshSrc = app.slice(app.indexOf('async function refreshStatus()'), app.indexOf('// Shortcut/startup part'));
  const els = Object.fromEntries([
    'status-relay', 'status-latency', 'status-summary-relay', 'status-replies-row',
    'status-replies', 'status-owner', 'status-relay-note', 'status-card',
  ].map(id => [id, { hidden: true, textContent: '', className: '' }]));
  const context = vm.createContext({
    IS_SUPER_SESSION_DIALOG: false,
    window: { location: { hash: '' } },
    state: { route: { name: 'settings' } },
    document: {
      getElementById: id => els[id],
      querySelectorAll: () => [],
    },
    get: async path => {
      if (path === '/api/twin/status') throw new Error('HTTP 404');
      return {
        cfgLoaded: true,
        relayConnected: false,
        ownerUpn: 'owner@example.test',
        replyCount: 0,
        lastConnectError: 'Pre-Relay authentication failed: WinError 5',
      };
    },
    setRelayStatus() {},
    syncRelayReconnectButtons() {},
    updateLatencyPill() {},
    syncTasksVisibility() {},
  });
  vm.runInContext(refreshSrc, context);
  await context.refreshStatus();
  assert.equal(els['status-relay-note'].hidden, false);
  assert.match(els['status-relay-note'].textContent, /Pre-Relay authentication failed: WinError 5/);
});

test('refreshStatus re-triggers navigate when twin API becomes ready after a pre-mount wait', async () => {
  const refreshSrc = app.slice(app.indexOf('async function refreshStatus()'), app.indexOf('// Shortcut/startup part'));
  const els = Object.fromEntries([
    'status-relay', 'status-latency', 'status-summary-relay', 'status-replies-row',
    'status-replies', 'status-owner', 'status-relay-note', 'status-card',
    'status-conversations', 'status-main-agents', 'status-sub-agents', 'status-schedules',
  ].map(id => [id, { hidden: true, textContent: '', className: '' }]));
  let mounted = false;
  let navigated = 0;
  const context = vm.createContext({
    IS_SUPER_SESSION_DIALOG: false,
    window: { location: { hash: '#/conversations' } },
    state: { route: { name: 'conversations' }, twinApiReady: false, routeWaitingForApi: true },
    document: {
      getElementById: id => els[id],
      querySelectorAll: () => [],
    },
    get: async path => {
      if (path === '/api/twin/status') {
        if (!mounted) throw Object.assign(new Error('Twin is finishing startup…'), { status: 503, code: 'STARTING' });
        return {
          relay: { connected: true, details: { lastConnectError: null } },
          owner: { upn: 'owner@example.test' },
          conversationCount: 0,
          mainAgentCount: 1,
          subAgentCount: 0,
          scheduleCount: 0,
          personalForkEnabled: false,
          updateChannel: 'stable',
        };
      }
      return { cfgLoaded: true, relayConnected: false, uiMounted: false, ownerUpn: 'owner@example.test', replyCount: 0 };
    },
    setRelayStatus() {},
    syncRelayReconnectButtons() {},
    updateLatencyPill() {},
    syncTasksVisibility() {},
    syncSuperSessionVisibility() {},
    navigate() { navigated++; },
  });
  vm.runInContext(refreshSrc, context);

  // First poll: runtime still starting -> does not re-navigate yet.
  await context.refreshStatus();
  assert.equal(context.state.twinApiReady, false);
  assert.equal(navigated, 0);

  // Second poll: runtime mounted & connected -> auto-recovers the waiting route once.
  mounted = true;
  await context.refreshStatus();
  assert.equal(context.state.twinApiReady, true);
  assert.equal(context.state.routeWaitingForApi, false);
  assert.equal(navigated, 1);

  // Third poll: already ready and no longer waiting -> does not re-navigate again.
  await context.refreshStatus();
  assert.equal(navigated, 1);

  // Concurrent race: twinApiReady already flipped true while a prior navigate()
  // 503 catch later marked routeWaitingForApi = true -> next poll still recovers.
  context.state.routeWaitingForApi = true;
  await context.refreshStatus();
  assert.equal(context.state.routeWaitingForApi, false);
  assert.equal(navigated, 2);
});

test('30-second wait timeout while backend keeps retrying shows non-terminal retrying state and reflects automatic recovery', async () => {
  const f = fixture();
  f.statusQueue.push({ relayConnected: false, relayReconnecting: true, signedIn: true, lastConnectError: null });
  await f.context.reconnectRelay();
  assert.equal(f.requests.length, 1, 'wait timeout must not trigger a duplicate POST /api/reconnect');
  const waitToast = f.toasts.at(-1);
  assert.equal(waitToast.error, false, 'ongoing background retry is not a terminal failure');
  assert.equal(waitToast.persist, true);
  assert.equal(waitToast.warn, true);
  assert.equal(waitToast.key, 'relay-reconnect');
  assert.match(waitToast.message, /continuing to retry in the background/i);
  assert.equal(f.ids['status-summary-relay'].textContent, 'Reconnecting…');
  assert.equal(f.ids['status-card'].className, 'status-card warn');
  assert.equal(f.ids['settings-relay-status'].textContent, 'reconnecting');
  assert.equal(f.ids['settings-relay-status'].className, 'status-pill warn');
  assert.equal(f.ids['status-relay-note'].hidden, false);
  assert.match(f.ids['status-relay-note'].textContent, /background retries are continuing/i);
  assert.doesNotMatch(f.ids['status-relay-note'].textContent, /\bnull\b/, 'replaceChildren must not stringify null');
  assert.doesNotMatch(f.ids['status-relay-note'].textContent, /Last relay error/i);
  assert.equal(f.ids['settings-relay-note-label'].textContent, 'Reconnect status');
  assert.equal(f.ids['settings-relay-note'].hidden, false);

  // Subsequent background recovery clears wait-timeout state, dismisses the notice, and confirms recovery.
  f.context.syncRelayRecoveryState({ connected: true, reconnecting: false, relayError: null });
  f.context.setRelayStatus(f.ids['status-relay'], f.ids['status-summary-relay'], true, { reconnecting: false });
  f.context.renderRelayStatusNote({ connected: true, reconnecting: false, relayError: null });
  assert.ok(f.dismissed.includes('relay-reconnect'));
  assert.equal(f.toasts.at(-1).message, 'Connected to relay');
  assert.equal(f.toasts.at(-1).error, false);
  assert.equal(f.ids['status-summary-relay'].textContent, 'Connected');
  assert.equal(f.ids['status-relay-note'].hidden, true);
  assert.equal(f.ids['settings-relay-note'].hidden, true);
});

test('backend terminal error or stopped retries after wait timeout supersedes wait notice with actionable error', async () => {
  for (const scenario of ['backend-error', 'retries-stopped']) {
    const f = fixture();
    f.statusQueue.push({ relayConnected: false, relayReconnecting: true, signedIn: true, lastConnectError: null });
    await f.context.reconnectRelay();
    assert.equal(f.toasts.at(-1).warn, true);

    const relayError = scenario === 'backend-error' ? 'sign-in required: token expired' : null;
    f.context.syncRelayRecoveryState({ connected: false, reconnecting: false, relayError });
    f.context.setRelayStatus(f.ids['status-relay'], f.ids['status-summary-relay'], false, { reconnecting: false });
    f.context.renderRelayStatusNote({ connected: false, reconnecting: false, relayError });

    const latest = f.toasts.at(-1);
    assert.equal(latest.error, true);
    assert.equal(latest.persist, true);
    assert.equal(latest.key, 'relay-reconnect');
    assert.equal(f.ids['status-summary-relay'].textContent, 'Offline');
    assert.equal(f.ids['status-relay-note'].hidden, false);
    if (scenario === 'backend-error') {
      assert.match(latest.message, /sign-in required: token expired/);
      assert.match(f.ids['status-relay-note'].textContent, /Last relay error: sign-in required: token expired/);
      assert.equal(f.ids['settings-relay-note-label'].textContent, 'Last error');

      // Re-trying and hitting the same backend error after another wait timeout still upgrades the wait notice.
      f.statusQueue.push({ relayConnected: false, relayReconnecting: true, signedIn: true, lastConnectError: null });
      await f.context.reconnectRelay();
      assert.equal(f.toasts.at(-1).warn, true);
      f.context.syncRelayRecoveryState({ connected: false, reconnecting: false, relayError });
      assert.equal(f.toasts.at(-1).error, true);
      assert.match(f.toasts.at(-1).message, /sign-in required: token expired/);
    } else {
      assert.match(latest.message, /Background reconnect stopped/i);
      assert.match(f.ids['status-relay-note'].textContent, /Last reconnect error:/);
      assert.equal(f.ids['settings-relay-note-label'].textContent, 'Reconnect error');
    }
  }
});

test('error and persistent toasts stay visible past 4.5s, survive routine toasts, and support Copy + Dismiss', async () => {
  const timers = new Map();
  let nextTimerId = 1;
  const copied = [];
  class ToastEl {
    constructor(tag = 'div') {
      this.tag = tag;
      this.attributes = {};
      this.listeners = {};
      this.children = [];
      this.className = '';
      this.textContent = '';
      this.classList = {
        _set: new Set(['hidden']),
        add: (...cls) => cls.forEach(c => this.classList._set.add(c)),
        remove: (...cls) => cls.forEach(c => this.classList._set.delete(c)),
        toggle: (c, force) => (force === undefined ? !this.classList._set.has(c) : force)
          ? this.classList._set.add(c)
          : this.classList._set.delete(c),
        contains: c => this.classList._set.has(c),
      };
    }
    setAttribute(key, value) {
      this.attributes[key] = value;
      if (key === 'class') this.className = String(value);
    }
    addEventListener(event, handler) { this.listeners[event] = handler; }
    appendChild(child) { this.children.push(child); return child; }
    replaceChildren(...children) {
      this.children = children.map(c => (c instanceof ToastEl ? c : String(c)));
      const collect = node => typeof node === 'string'
        ? node
        : node.children?.length
          ? node.children.map(collect).join('')
          : (node.textContent || '');
      this.textContent = this.children.map(collect).join('');
    }
  }
  const toastEl = new ToastEl('div');
  const context = vm.createContext({
    Node: ToastEl,
    toast: toastEl,
    document: {
      createElement: tag => new ToastEl(tag),
      createTextNode: text => Object.assign(new ToastEl('#text'), { textContent: String(text) }),
    },
    navigator: {
      clipboard: { writeText: async text => { copied.push(text); } },
    },
    setTimeout: (fn, ms) => {
      const id = nextTimerId++;
      timers.set(id, { fn, ms });
      return id;
    },
    clearTimeout: id => { timers.delete(id); },
  });
  vm.runInContext(hSource + toastSource, context);

  context.showToast('Reconnect failed: BOT_DISABLED', { error: true, persist: true, key: 'relay-reconnect' });
  assert.equal(toastEl.classList.contains('hidden'), false);
  assert.equal(timers.size, 0, 'error toasts must not schedule a 4500ms auto-hide timer');
  assert.match(toastEl.textContent, /Reconnect failed: BOT_DISABLED/);

  // Routine info toast appears alongside the error and auto-hides without overwriting the error.
  context.showToast('saved');
  assert.equal(timers.size, 1);
  assert.equal(toastEl.children.length, 2);
  assert.match(toastEl.textContent, /Reconnect failed: BOT_DISABLED/);
  assert.match(toastEl.textContent, /saved/);
  for (const [id, entry] of [...timers.entries()]) {
    timers.delete(id);
    assert.equal(entry.ms, 4500);
    entry.fn();
  }
  assert.equal(toastEl.classList.contains('hidden'), false, 'error toast remains visible after transient toast expires');
  assert.equal(toastEl.children.length, 1);
  assert.match(toastEl.textContent, /Reconnect failed: BOT_DISABLED/);

  // Copy button copies exact error text and keeps the error toast visible while showing transient feedback.
  const findButtons = node => [
    ...(node.tag === 'button' ? [node] : []),
    ...(node.children || []).flatMap(findButtons),
  ];
  const [copyBtn, dismissBtn] = findButtons(toastEl.children[0]);
  assert.equal(copyBtn.children[0].textContent, 'Copy');
  copyBtn.listeners.click();
  await new Promise(resolve => setImmediate(resolve));
  assert.deepEqual(copied, ['Reconnect failed: BOT_DISABLED']);
  assert.equal(toastEl.children.length, 2);
  assert.match(toastEl.children[0].children[0].children[0].textContent, /Reconnect failed: BOT_DISABLED/);

  // Dismiss removes the error toast; once transient toast expires, region hides.
  dismissBtn.listeners.click();
  for (const [id, entry] of [...timers.entries()]) {
    timers.delete(id);
    entry.fn();
  }
  assert.equal(toastEl.classList.contains('hidden'), true);
});

test('relay status distinguishes initial Starting… phase from Reconnecting… and Offline', () => {
  const f = fixture();
  f.context.setRelayStatus(f.ids['status-relay'], f.ids['status-summary-relay'], false, { starting: true, reconnecting: true });
  f.context.renderRelayStatusNote({ connected: false, starting: true, reconnecting: true, relayError: null });
  assert.equal(f.ids['status-relay'].textContent, 'Starting…');
  assert.equal(f.ids['status-summary-relay'].textContent, 'Starting…');
  assert.equal(f.ids['status-card'].className, 'status-card warn');
  assert.equal(f.ids['settings-relay-status'].textContent, 'starting');
  assert.equal(f.ids['settings-relay-status'].className, 'status-pill warn');
  assert.equal(f.ids['status-relay-note'].hidden, false);
  assert.match(f.ids['status-relay-note'].textContent, /Starting Twin and connecting to relay/i);
  assert.equal(f.ids['settings-relay-note-label'].textContent, 'Startup status');

  // Once startup completes and socket.io retries in the background, UI transitions to Reconnecting….
  f.context.setRelayStatus(f.ids['status-relay'], f.ids['status-summary-relay'], false, { starting: false, reconnecting: true });
  f.context.renderRelayStatusNote({ connected: false, starting: false, reconnecting: true, relayError: null });
  assert.equal(f.ids['status-relay'].textContent, 'Reconnecting…');
  assert.equal(f.ids['settings-relay-status'].textContent, 'reconnecting');
  assert.equal(f.ids['settings-relay-note-label'].textContent, 'Reconnect status');
  assert.match(f.ids['status-relay-note'].textContent, /Reconnecting to relay in the background/i);
});

test('frontend reconnect error record remains inspectable, copyable, and dismissible in status panel and settings', async () => {
  const f = fixture();
  f.context.fetch = async () => {
    f.requests.push({});
    return { ok: false, status: 403, json: async () => ({ error: 'BOT_DISABLED' }) };
  };
  await f.context.reconnectRelay();
  assert.equal(f.ids['status-relay-note'].hidden, false);
  assert.match(f.ids['status-relay-note'].textContent, /Last reconnect error: BOT_DISABLED/);
  assert.equal(f.ids['settings-relay-note-label'].textContent, 'Reconnect error');
  assert.equal(f.ids['settings-relay-note'].hidden, false);

  const findButtons = node => [
    ...(node.tag === 'button' ? [node] : []),
    ...(node.children || []).flatMap(findButtons),
  ];
  const [copyBtn, dismissBtn] = findButtons(f.ids['status-relay-note']);
  await copyBtn.listeners.click();
  assert.equal(f.context.copiedText, 'BOT_DISABLED');

  dismissBtn.listeners.click();
  assert.equal(f.ids['status-relay-note'].hidden, true);
  assert.equal(f.ids['settings-relay-note'].hidden, true);
  assert.ok(f.dismissed.includes('relay-reconnect'));
});

test('reconnect waits while pre-auth token refresh is in flight (signedIn: false + relayReconnecting: true)', async () => {
  const f = fixture();
  f.statusQueue.push(
    { relayConnected: false, relayReconnecting: true, signedIn: false, lastConnectError: null },
    { relayConnected: false, relayReconnecting: true, signedIn: false, lastConnectError: null },
    { relayConnected: true, relayReconnecting: false, signedIn: true, lastConnectError: null },
  );
  await f.context.reconnectRelay();
  assert.equal(f.requests.length, 1);
  assert.equal(f.toasts.at(-1).error, false);
  assert.equal(f.toasts.at(-1).message, 'Connected to relay');

  // If signedIn stays false after background retries stop, still report the sign-in requirement.
  const f2 = fixture();
  f2.statusQueue.push({ relayConnected: false, relayReconnecting: false, signedIn: false, lastConnectError: null });
  await f2.context.reconnectRelay();
  assert.equal(f2.toasts.at(-1).error, true);
  assert.match(f2.toasts.at(-1).message, /Sign in on the Settings page before reconnecting/);
});

test('advisory connectivity hint (GSA) renders while disconnected and clears on connect', () => {
  const f = fixture();
  const hint = 'Global Secure Access (GSA) is installed on this machine — verify GSA is not paused or signed out, then retry.';

  // While reconnecting: hint renders alongside reconnect status in both status card and settings.
  f.context.renderRelayStatusNote({ connected: false, reconnecting: true, starting: false, relayError: null, relayHint: hint });
  assert.equal(f.ids['status-relay-note'].hidden, false);
  assert.match(f.ids['status-relay-note'].textContent, /Reconnecting to relay in the background/);
  assert.match(f.ids['status-relay-note'].textContent, /Global Secure Access \(GSA\)/);
  assert.doesNotMatch(f.ids['status-relay-note'].textContent, /\bnull\b/);
  assert.equal(f.ids['settings-relay-note'].hidden, false);
  assert.match(f.ids['settings-relay-note'].textContent, /Global Secure Access \(GSA\)/);
  assert.doesNotMatch(f.ids['settings-relay-note'].textContent, /\bnull\b/);

  // Offline without reconnecting or lastConnectError: hint renders standalone without literal "null".
  f.context.renderRelayStatusNote({ connected: false, reconnecting: false, starting: false, relayError: null, relayHint: hint });
  assert.equal(f.ids['status-relay-note'].hidden, false);
  assert.match(f.ids['status-relay-note'].textContent, /Global Secure Access \(GSA\)/);
  assert.doesNotMatch(f.ids['status-relay-note'].textContent, /\bnull\b/);
  assert.equal(f.ids['settings-relay-note-label'].textContent, 'Connectivity hint');

  // Once connected: note is hidden even if a stale hint argument is passed.
  f.context.renderRelayStatusNote({ connected: true, reconnecting: false, starting: false, relayError: null, relayHint: hint });
  assert.equal(f.ids['status-relay-note'].hidden, true);
  assert.equal(f.ids['settings-relay-note'].hidden, true);
});
