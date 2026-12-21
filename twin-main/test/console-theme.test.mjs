// Copyright (c) Microsoft Corporation.
// Licensed under the MIT License.

import assert from 'node:assert/strict';
import { mkdtempSync, readFileSync, rmSync, writeFileSync } from 'node:fs';
import { tmpdir } from 'node:os';
import { join } from 'node:path';
import test from 'node:test';
import vm from 'node:vm';

const themeScript = readFileSync(new URL('../src/web/static/theme.js', import.meta.url), 'utf8');

function environment(pathname = '/', storage = new Map(), opts = {}) {
  const properties = new Map();
  const events = [];
  const root = {
    dataset: {},
    style: {
      setProperty: (k, v) => properties.set(k, v),
      removeProperty: (k) => properties.delete(k),
      getPropertyValue: (k) => properties.get(k) ?? '',
    },
  };
  const win = {
    location: { pathname },
    dispatchEvent: (ev) => events.push(ev.type),
  };
  const localStorage = {
    getItem: (k) => (storage.has(k) ? storage.get(k) : null),
    setItem: (k, v) => {
      if (opts.writeError) throw new Error('Storage blocked');
      storage.set(k, String(v));
    },
    removeItem: (k) => {
      if (opts.writeError) throw new Error('Storage blocked');
      storage.delete(k);
    },
  };
  const context = vm.createContext({
    window: win,
    document: { documentElement: root },
    getComputedStyle: () => ({
      getPropertyValue: (name) => {
        const dark = root.dataset.theme === 'dark';
        const palette = dark
          ? { '--bg': '#141414', '--bg-elev': '#1f1f1f', '--bg-elev2': '#292929', '--bg-hover': '#333333' }
          : { '--bg': '#f5f5f5', '--bg-elev': '#ffffff', '--bg-elev2': '#f0f0f0', '--bg-hover': '#ebebeb' };
        return properties.get(name) ?? palette[name] ?? '#ffffff';
      },
    }),
    localStorage,
    Event: class Event { constructor(type) { this.type = type; } },
    console,
  });
  vm.runInContext(themeScript, context);
  return { theme: win.__twinTheme, root, properties, events, storage };
}

test('window.__twinTheme.sync applies server state, skips redundant events, and tolerates blocked storage', () => {
  const storage = new Map([['twin.console.theme:', JSON.stringify({ mode: 'light', accent: '#d10a0a' })]]);
  const ctx = environment('/', storage);
  assert.equal(ctx.theme.get().accent, '#d10a0a');
  const initialEvents = ctx.events.length;

  // Authoritative bot theme replaces stale browser-cached color
  ctx.theme.sync({ mode: 'light', accent: '#A08EBC' });
  assert.deepEqual({ ...ctx.theme.get() }, { mode: 'light', accent: '#a08ebc' });
  assert.equal(ctx.events.length, initialEvents + 1);
  assert.equal(storage.get('twin.console.theme:'), JSON.stringify({ mode: 'light', accent: '#a08ebc' }));

  // Repeated identical sync (e.g. 5s status poll) does not re-dispatch twin-theme-change
  ctx.theme.sync({ mode: 'light', accent: '#a08ebc' });
  assert.equal(ctx.events.length, initialEvents + 1);

  // Sync null resets to default Light + Teams purple and clears cache
  ctx.theme.sync(null);
  assert.deepEqual({ ...ctx.theme.get() }, { mode: 'light', accent: null });
  assert.equal(ctx.properties.size, 0);
  assert.equal(storage.has('twin.console.theme:'), false);
  assert.equal(ctx.events.length, initialEvents + 2);

  // Storage write failure does not prevent applying bot-synced theme
  const blocked = environment('/', new Map(), { writeError: true });
  blocked.theme.sync({ mode: 'dark', accent: '#008080' });
  assert.deepEqual({ ...blocked.theme.get() }, { mode: 'dark', accent: '#008080' });
  assert.equal(blocked.root.dataset.theme, 'dark');
  assert.throws(() => blocked.theme.sync({ mode: 'invalid', accent: null }), /Appearance requires/);
});

test('backend persists consoleTheme in local-overrides.json, exposes it on /api/twin/status, and validates requests', async () => {
  const { default: express } = await import('express');
  const { registerWebRoutes } = await import('../dist/web/server.js');
  const dir = mkdtempSync(join(tmpdir(), 'twin-console-theme-'));
  const configPaths = {
    dataDir: dir,
    configPath: join(dir, 'config.json'),
    overridesPath: join(dir, 'local-overrides.json'),
    tokenCachePath: join(dir, 'token-cache.json'),
  };
  writeFileSync(configPaths.overridesPath, JSON.stringify({ autoUpdateChannel: 'preview' }, null, 2));

  const webApp = express();
  webApp.use(express.json());
  registerWebRoutes(webApp, {
    log: () => {},
    configPaths,
    describeRelay: async () => ({ connected: true }),
    conversations: { list: () => [] },
    schedules: { list: () => [] },
  });
  const server = await new Promise((resolve) => {
    const running = webApp.listen(0, '127.0.0.1', () => resolve(running));
  });
  const base = `http://127.0.0.1:${server.address().port}`;

  try {
    // Default unset -> null
    let status = await (await fetch(`${base}/api/twin/status`)).json();
    assert.equal(status.consoleTheme, null);

    // Save valid theme -> persisted alongside sibling overrides and accent lowercased
    let res = await fetch(`${base}/api/twin/console-theme/config`, {
      method: 'PUT',
      headers: { 'content-type': 'application/json' },
      body: JSON.stringify({ theme: { mode: 'dark', accent: '#A08EBC' } }),
    });
    assert.equal(res.status, 200);
    assert.deepEqual(await res.json(), { theme: { mode: 'dark', accent: '#a08ebc' } });
    const onDisk = JSON.parse(readFileSync(configPaths.overridesPath, 'utf8'));
    assert.deepEqual(onDisk.consoleTheme, { mode: 'dark', accent: '#a08ebc' });
    assert.equal(onDisk.autoUpdateChannel, 'preview');

    status = await (await fetch(`${base}/api/twin/status`)).json();
    assert.deepEqual(status.consoleTheme, { mode: 'dark', accent: '#a08ebc' });

    // Reset to null -> removes key cleanly while keeping sibling overrides
    res = await fetch(`${base}/api/twin/console-theme/config`, {
      method: 'PUT',
      headers: { 'content-type': 'application/json' },
      body: JSON.stringify({ theme: null }),
    });
    assert.equal(res.status, 200);
    assert.deepEqual(await res.json(), { theme: null });
    const cleared = JSON.parse(readFileSync(configPaths.overridesPath, 'utf8'));
    assert.equal('consoleTheme' in cleared, false);
    assert.equal(cleared.autoUpdateChannel, 'preview');

    // Invalid payloads -> 400
    for (const body of [
      { theme: { mode: 'system', accent: null } },
      { theme: { mode: 'light', accent: 'red' } },
      { theme: { mode: 'light', accent: '#fff' } },
      { theme: { mode: 'light', accent: null, extra: true } },
      { mode: 'dark' },
    ]) {
      res = await fetch(`${base}/api/twin/console-theme/config`, {
        method: 'PUT',
        headers: { 'content-type': 'application/json' },
        body: JSON.stringify(body),
      });
      assert.equal(res.status, 400);
    }

    // Cross-site request -> 403
    res = await fetch(`${base}/api/twin/console-theme/config`, {
      method: 'PUT',
      headers: { 'content-type': 'application/json', 'sec-fetch-site': 'cross-site' },
      body: JSON.stringify({ theme: { mode: 'dark', accent: null } }),
    });
    assert.equal(res.status, 403);

    // Corrupted on-disk value -> /api/twin/status falls back to null cleanly
    writeFileSync(configPaths.overridesPath, JSON.stringify({ consoleTheme: { mode: 'bogus', accent: 123 } }));
    status = await (await fetch(`${base}/api/twin/status`)).json();
    assert.equal(status.consoleTheme, null);
  } finally {
    await new Promise((resolve) => server.close(resolve));
    rmSync(dir, { recursive: true, force: true });
  }
});

test('app.js syncs bot theme across browsers, coalesces rapid saves, rolls back on PUT failure, and marks theme bot-scoped', async () => {
  const { SETTINGS_ENTRIES } = await import('../src/web/static/settings-navigation.js');
  assert.equal(SETTINGS_ENTRIES.theme.scope, 'bot');

  const appSource = readFileSync(new URL('../src/web/static/app.js', import.meta.url), 'utf8');
  const start = appSource.indexOf('let savedConsoleTheme = null;');
  const end = appSource.indexOf("\nrouteMenu.addEventListener('click'", start);
  assert.notEqual(start, -1, 'console theme sync helpers must exist in app.js');
  assert.notEqual(end, -1, 'console theme sync block must terminate cleanly');
  const themeSyncBlock = appSource.slice(start, end);

  const browserA = environment('/', new Map([['twin.console.theme:', JSON.stringify({ mode: 'light', accent: '#a08ebc' })]]));
  const browserB = environment('/', new Map([['twin.console.theme:', JSON.stringify({ mode: 'light', accent: '#d10a0a' })]]));

  const runSurface = (surface, putImpl, twinApiReady = true) => {
    const toasts = [];
    const context = vm.createContext({
      window: { __twinTheme: surface.theme },
      state: { twinApiReady },
      put: putImpl,
      showToast: (msg, opts) => toasts.push({ msg, error: !!opts?.error }),
    });
    vm.runInContext(themeSyncBlock, context);
    return { context, toasts };
  };

  // Coalescing: rapid color picks send first immediately and coalesce trailing drags into one final PUT
  const putCalls = [];
  let releaseFirst;
  let firstCall = true;
  const surfaceA = runSurface(browserA, async (path, body) => {
    putCalls.push({ path, body: JSON.parse(JSON.stringify(body)) });
    if (firstCall) {
      firstCall = false;
      await new Promise((resolve) => { releaseFirst = resolve; });
    }
    return { theme: body.theme };
  });

  const p1 = surfaceA.context.persistConsoleTheme({ mode: 'light', accent: '#111111' });
  const p2 = surfaceA.context.persistConsoleTheme({ mode: 'light', accent: '#222222' });
  const p3 = surfaceA.context.persistConsoleTheme({ mode: 'light', accent: '#333333' });
  assert.equal(putCalls.length, 1);
  assert.deepEqual({ ...browserA.theme.get() }, { mode: 'light', accent: '#333333' });
  releaseFirst();
  await Promise.all([p1, p2, p3]);
  assert.deepEqual(putCalls, [
    { path: '/api/twin/console-theme/config', body: { theme: { mode: 'light', accent: '#111111' } } },
    { path: '/api/twin/console-theme/config', body: { theme: { mode: 'light', accent: '#333333' } } },
  ]);

  // Second browser initially had stale #d10a0a; syncing from bot converges it to #333333
  const surfaceB = runSurface(browserB, async () => { throw new Error('Network down'); });
  surfaceB.context.syncConsoleTheme({ mode: 'light', accent: '#333333' });
  assert.deepEqual({ ...browserB.theme.get() }, { mode: 'light', accent: '#333333' });

  // Failed PUT on second browser rolls back to last server-saved theme and surfaces toast
  await surfaceB.context.persistConsoleTheme({ mode: 'dark', accent: '#ff0000' });
  assert.deepEqual({ ...browserB.theme.get() }, { mode: 'light', accent: '#333333' });
  assert.equal(surfaceB.toasts.length, 1);
  assert.equal(surfaceB.toasts[0].error, true);
  assert.match(surfaceB.toasts[0].msg, /Could not save appearance: Network down/);

  // Unconfigured onboarding falls back to browser storage without calling PUT
  const onboardStorage = new Map();
  const onboardSurface = environment('/', onboardStorage);
  let onboardPutCalled = false;
  const onboard = runSurface(onboardSurface, async () => { onboardPutCalled = true; }, false);
  await onboard.context.persistConsoleTheme({ mode: 'dark', accent: '#008080' });
  assert.equal(onboardPutCalled, false);
  assert.deepEqual({ ...onboardSurface.theme.get() }, { mode: 'dark', accent: '#008080' });
});
