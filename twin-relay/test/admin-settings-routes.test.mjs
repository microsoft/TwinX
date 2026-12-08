import assert from 'node:assert/strict';
import { createHmac } from 'node:crypto';
import { mkdtemp, rm } from 'node:fs/promises';
import { join } from 'node:path';
import test from 'node:test';
import express from 'express';
import JSZip from 'jszip';

import { AdminSettingsStore } from '../dist/portal/admin-settings.js';
import { buildAuth } from '../dist/portal/auth.js';
import { buildPortalRouter } from '../dist/portal/routes.js';
import { BotRevisionConflictError } from '../dist/registry/bots-repo.js';
import { PresenceHistoryCursorError } from '../dist/registry/presence-history.js';
import { PeerRoutingStore } from '../dist/peer/routing-store.js';
import { log } from '../dist/shared/log.js';
import { messageStats } from '../dist/shared/message-stats.js';
import { csrfHeaders, generation, sessionStore } from './fixtures/portal-session.mjs';

const ADMIN = '00000000-0000-4000-8000-000000000003';
const USER = '00000000-0000-4000-8000-000000000004';
const COOKIE_SECRET = 'admin-settings-route-test-secret';

function portalCookie(oid, mode = 'browser') {
  const body = Buffer.from(JSON.stringify({
    oid, upn: `${oid}@example.test`, name: 'Portal user',
    exp: Date.now() + 60_000, authMode: 'browser', generation,
  })).toString('base64url');
  const mac = createHmac('sha256', COOKIE_SECRET).update('portal-session-v2:' + body).digest('base64url');
  return mode === 'no-csrf' ? `twin_portal_session=${body}.${mac}; _test_no_csrf=1` : `twin_portal_session=${body}.${mac}`;
}

const rawFetch = globalThis.fetch;
function fetch(url, init = {}) {
  const method = String(init.method ?? 'GET').toUpperCase();
  const headers = { ...(init.headers ?? {}) };
  if (method !== 'GET' && method !== 'HEAD' && headers.cookie) {
    const noAutoCsrf = headers.cookie.includes('_test_no_csrf=1');
    if (noAutoCsrf) {
      headers.cookie = headers.cookie.replace(/;\s*_test_no_csrf=1/g, '');
    }
    if (!noAutoCsrf) {
      const u = new URL(String(url));
      if (!('origin' in headers)) headers.origin = u.origin;
      if (!('sec-fetch-site' in headers)) headers['sec-fetch-site'] = 'same-origin';
      if (!('x-twin-csrf' in headers)) Object.assign(headers, csrfHeaders(headers.cookie, COOKIE_SECRET));
    } else if ('origin' in headers && 'sec-fetch-site' in headers && !('x-twin-csrf' in headers)) {
      Object.assign(headers, csrfHeaders(headers.cookie, COOKIE_SECRET));
    }
  }
  return rawFetch(url, { ...init, headers });
}

async function makeServer(t, options = {}) {
  const dir = await mkdtemp(join(process.cwd(), '.twin-admin-settings-route-'));
  const cfg = {
    port: 0, tenantId: 'tenant', appRegClientId: 'app', twinScope: 'twin.connect',
    publicBaseUrl: 'http://127.0.0.1', azureSubscriptionId: 'subscription',
    azureResourceGroup: 'resource-group', azureRegion: 'eastus2', runningOnAzure: false,
    registryDbPath: join(dir, 'registry.json'), cookieSecret: COOKIE_SECRET,
    uamiClientId: '', admins: [ADMIN], creatorBootstrap: [],
    settingsPath: join(dir, 'portal-settings.json'), offlineNotice: true,
  };
  const adminSettings = AdminSettingsStore.local(cfg.settingsPath);
  await adminSettings.init();
  const bot = {
    manifestId: '11111111-1111-4111-8111-111111111111',
    botAppId: 'bot', ownerOid: USER, ownerUpn: 'user@example.test',
    ownerDisplayName: 'User', displayName: 'Bot', status: 'active',
    presenceNotificationsEnabled: false,
    adminEnabled: null, revision: 'r1',
    adminPeerSendEnabled: true, adminPeerReceiveEnabled: true,
    createdAt: 1, updatedAt: 1, iconColor: null, iconOutline: null,
    presetSlug: null, provisioningMode: 'auto',
  };
  const repo = {
    reload: async (mode) => { await options.onRepoReload?.(bot, mode); },
    getByBotAppId: (id) => id === bot.botAppId ? bot : null,
    listByOwnerOid: () => options.includeOwnedBot ? [bot] : [],
    listAll: () => [bot],
    listActive: () => [bot],
    refreshOwnerOnSignIn: async () => {},
    setPresenceNotificationsEnabled: async (_id, enabled, revision) => {
      if (options.presenceWriteFails) throw new Error('test write failure');
      if (revision !== bot.revision) throw new BotRevisionConflictError();
      Object.assign(bot, { presenceNotificationsEnabled: enabled, revision: `r${Number(bot.revision.slice(1)) + 1}` });
      await options.onPresenceWrite?.(bot, adminSettings);
      return bot;
    },
    setStatus: async (_id, status, revision) => {
      if (revision !== bot.revision) {
        throw new BotRevisionConflictError();
      }
      Object.assign(bot, { status, revision: `r${Number(bot.revision.slice(1)) + 1}` });
      return bot;
    },
    setAdminEnabled: async (_id, adminEnabled, revision) => {
      if (revision !== bot.revision) {
        throw new BotRevisionConflictError();
      }
      Object.assign(bot, { adminEnabled, revision: `r${Number(bot.revision.slice(1)) + 1}` });
      return bot;
    },
    setAdminPeerEnabled: async (_id, direction, enabled, revision) => {
      if (options.peerWriteFails) throw new Error('test Peer write failure');
      if (revision !== bot.revision) throw new BotRevisionConflictError();
      const saved = { ...bot,
        [direction === 'send' ? 'adminPeerSendEnabled' : 'adminPeerReceiveEnabled']: enabled,
        revision: `r${Number(bot.revision.slice(1)) + 1}`,
      };
      Object.assign(bot, saved);
      return saved;
    },
  };
  const app = express();
  app.use('/portal', buildPortalRouter({
    authFactory: (c, hooks) => buildAuth(c, { ...hooks, sessionStore }),
    cfg, repo,
    settings: { get: () => ({ allowedCreators: [], dbAdmins: [] }) },
    adminSettings,
    peerRouting: options.peerRouting,
    users: { upsertSignIn: async () => {}, listAll: () => [] },
    onRegistryChange() {},
    onPresenceSettingsChanged: (botAppId) => options.presenceChanges?.push(botAppId ?? 'global'),
    onPresenceRetentionChanged: () => options.retentionChanges?.push('retention'),
    presenceHistory: options.presenceHistory,
    getConnectionInfo: () => ({ connected: false, connectedSince: null, ownerUpn: null, caps: [] }),
    kickBot: (_id, reason) => { options.kicks?.push(reason); return true; },
    sendCommand: () => false,
    identities: options.identities,
  }));
  const server = await new Promise((resolve) => {
    const listener = app.listen(0, '127.0.0.1', () => resolve(listener));
  });
  const base = `http://127.0.0.1:${server.address().port}`;
  cfg.publicBaseUrl = base;
  t.after(async () => {
    await new Promise((resolve) => server.close(resolve));
    await rm(dir, { recursive: true, force: true });
  });
  return { base, adminSettings, bot };
}

test('enrollment admin settings are independently hot-applied and reject non-admin or stale changes', async t => {
  const { base } = await makeServer(t);
  const initial = await settings(base);
  const input = { ...initial, creatorSelfEnrollmentEnabled: true, peerSelfEnrollmentEnabled: false };
  assert.equal((await postSettings(base, input, portalCookie(USER))).status, 403);
  assert.equal((await postSettings(base, { ...input, creatorSelfEnrollmentEnabled: 'bad' })).status, 400);
  const response = await postSettings(base, input);
  assert.equal(response.status, 200);
  const saved = await response.json();
  assert.equal(saved.creatorSelfEnrollmentEnabled, true);
  assert.equal(saved.peerSelfEnrollmentEnabled, false);
  assert.equal(saved.disconnectedSockets, 0);
  assert.equal((await postSettings(base, initial)).status, 412);
  const page = await fetch(`${base}/portal/creators/join`, { redirect: 'manual', headers: { cookie: portalCookie(USER) } });
  assert.equal(page.status, 302);
  const denied = await fetch(`${base}/portal/peer/join`, {
    method: 'POST', headers: { cookie: portalCookie(USER), origin: base }, body: new URLSearchParams({ consent: 'yes' }),
  });
  assert.equal(denied.status, 403);
  const form = new URLSearchParams({
    revision: saved.revision, agentAuthMode: saved.agentAuthMode, botOfflineAutoReply: saved.botOfflineAutoReply,
    creatorSelfEnrollmentEnabled: 'off', peerSelfEnrollmentEnabled: 'off',
  });
  form.append('peerSelfEnrollmentEnabled', 'on');
  const updated = await fetch(`${base}/portal/admin/settings`, { method: 'POST', redirect: 'manual', headers: { cookie: portalCookie(ADMIN) }, body: form });
  assert.equal(updated.status, 302);
  const latest = await settings(base);
  assert.equal(latest.creatorSelfEnrollmentEnabled, false);
  assert.equal(latest.peerSelfEnrollmentEnabled, true);
  assert.equal((await fetch(`${base}/portal/creators/join`, { headers: { cookie: portalCookie(USER) } })).status, 404);
});

test('Connector fallback settings are admin-only, validated, durable and revision guarded', async t => {
  const { base, adminSettings } = await makeServer(t);
  const initial = adminSettings.getCached();
  const post = (oid, body) => fetch(`${base}/portal/admin/settings`, {
    method: 'POST', headers: { cookie: portalCookie(oid), 'content-type': 'application/json', accept: 'application/json' },
    body: JSON.stringify(body),
  });
  const input = { ...initial, connectorFallbackEnabled: true };
  assert.equal((await post(USER, input)).status, 403);
  assert.equal((await post(ADMIN, { ...input, connectorFallbackEnabled: 'invalid' })).status, 400);
  assert.equal(await adminSettings.readConnectorFallbackEnabled(), false);
  const response = await post(ADMIN, input);
  assert.equal(response.status, 200);
  assert.equal(await adminSettings.readConnectorFallbackEnabled(), true);
  assert.equal((await post(ADMIN, { ...input, connectorFallbackEnabled: false })).status, 412);
  const form = new URLSearchParams({
    agentAuthMode: initial.agentAuthMode, botOfflineAutoReply: initial.botOfflineAutoReply,
    revision: adminSettings.getCached().revision, connectorFallbackEnabled: 'off',
  });
  const off = await fetch(`${base}/portal/admin/settings`, {
    method: 'POST', redirect: 'manual', headers: { cookie: portalCookie(ADMIN) }, body: form,
  });
  assert.equal(off.status, 302);
  assert.equal(await adminSettings.readConnectorFallbackEnabled(), false);
});

test('global Peer rate controls use the existing admin-only, revision-guarded JSON and HTML settings flow', async t => {
  const { base, adminSettings } = await makeServer(t);
  const initial = await settings(base);
  assert.equal(initial.peerMessageRateLimitEnabled, true);
  assert.equal(initial.peerMessageRateLimitPerHour, 60);
  const input = { ...initial, peerMessageRateLimitEnabled: false, peerMessageRateLimitPerHour: 90 };
  assert.equal((await postSettings(base, input, portalCookie(USER))).status, 403);
  assert.equal((await postSettings(base, input, portalCookie(ADMIN, 'no-csrf'))).status, 403);
  for (const invalid of [0, -1, 0.5, '60', null, [], {}, Number.MAX_SAFE_INTEGER + 1]) {
    const response = await postSettings(base, { ...input, peerMessageRateLimitPerHour: invalid });
    assert.equal(response.status, 400);
    assert.match((await response.json()).message, /Peer message rate limit/);
  }
  assert.equal((await postSettings(base, { ...input, peerMessageRateLimitEnabled: 'invalid' })).status, 400);
  assert.deepEqual(await adminSettings.readPeerMessageRateLimit(), { enabled: true, perHour: 60 });
  const savedResponse = await postSettings(base, input);
  assert.equal(savedResponse.status, 200);
  const saved = await savedResponse.json();
  assert.equal(saved.peerMessageRateLimitEnabled, false);
  assert.equal(saved.peerMessageRateLimitPerHour, 90);
  assert.equal(saved.disconnectedSockets, 0);
  assert.equal((await postSettings(base, input)).status, 412);
  const olderSave = await postSettings(base, {
    agentAuthMode: saved.agentAuthMode, botOfflineAutoReply: saved.botOfflineAutoReply, revision: saved.revision,
  });
  assert.equal(olderSave.status, 200);
  assert.deepEqual(await adminSettings.readPeerMessageRateLimit(), { enabled: false, perHour: 90 });
  const form = new URLSearchParams({
    agentAuthMode: saved.agentAuthMode, botOfflineAutoReply: saved.botOfflineAutoReply,
    revision: adminSettings.getCached().revision, peerMessageRateLimitEnabled: 'off',
    peerMessageRateLimitPerHour: '120',
  });
  form.append('peerMessageRateLimitEnabled', 'on');
  const postForm = () => fetch(`${base}/portal/admin/settings`, {
    method: 'POST', redirect: 'manual', headers: { cookie: portalCookie(ADMIN) }, body: form,
  });
  assert.equal((await postForm()).status, 302);
  assert.deepEqual(await adminSettings.readPeerMessageRateLimit(), { enabled: true, perHour: 120 });
  form.set('revision', adminSettings.getCached().revision);
  form.set('peerMessageRateLimitEnabled', 'off');
  assert.equal((await postForm()).status, 302);
  assert.deepEqual(await adminSettings.readPeerMessageRateLimit(), { enabled: false, perHour: 120 });
  form.set('revision', adminSettings.getCached().revision);
  for (const invalid of ['1.5', '-1', '', '1e2', 'NaN']) {
    form.set('peerMessageRateLimitPerHour', invalid);
    assert.equal((await postForm()).status, 400);
  }
  assert.deepEqual(await adminSettings.readPeerMessageRateLimit(), { enabled: false, perHour: 120 });
});

test('Admin Bots and availability writes retain default force', async t => {
  const modes = [];
  const { base } = await makeServer(t, { onRepoReload: (_bot, mode) => modes.push(mode) });
  const page = await fetch(`${base}/portal/admin/bots`, { headers: { cookie: portalCookie(ADMIN) } });
  assert.equal(page.status, 200);
  await page.text();
  assert.deepEqual(modes, [undefined]);
  const save = await fetch(`${base}/portal/admin/bots/bot/enabled`, {
    method: 'POST', redirect: 'manual',
    headers: { cookie: portalCookie(ADMIN), 'content-type': 'application/x-www-form-urlencoded' },
    body: 'override=disabled&revision=r1',
  });
  assert.equal(save.status, 302);
  assert.deepEqual(modes, [undefined, undefined]);
});

test('live message statistics are admin-only JSON, uncached, and linked only from Admin Settings', async t => {
  const { base } = await makeServer(t);
  messageStats.record('bot', 'peer', 'sent');
  const read = oid => fetch(`${base}/portal/admin/message-stats`, {
    redirect: 'manual', headers: oid ? { cookie: portalCookie(oid) } : {},
  });
  assert.notEqual((await read()).status, 200);
  const denied = await read(USER);
  assert.equal(denied.status, 403);
  assert.deepEqual(await denied.json(), { error: 'ADMIN_ONLY' });
  const response = await read(ADMIN);
  assert.equal(response.status, 200);
  assert.equal(response.headers.get('cache-control'), 'no-store');
  assert.match(response.headers.get('content-type'), /application\/json/);
  const text = await response.text();
  assert.match(text, /\n  "scope": "relay-process"/);
  const body = JSON.parse(text);
  assert.equal(body.processId, process.pid);
  assert.equal(body.timeZone, 'UTC');
  assert.equal(body.bots.find(bot => bot.botAppId === 'bot').cumulative.peer.sent, 1);
  assert.equal(body.bots.find(bot => bot.botAppId === 'bot').displayName, 'Bot');
  const adminPage = await fetch(`${base}/portal/admin/settings`, { headers: { cookie: portalCookie(ADMIN) } });
  assert.match(await adminPage.text(), /href="\/portal\/admin\/message-stats"/);
  const ownerPage = await fetch(`${base}/portal/`, { headers: { cookie: portalCookie(USER) } });
  assert.doesNotMatch(await ownerPage.text(), /\/portal\/admin\/message-stats/);
});

test('per-bot Peer switches are admin-only, CSRF-protected and revision guarded', async t => {
  const logs = [];
  for (const level of ['info', 'warn', 'error']) {
    t.mock.method(log, level, (_message, fields) => logs.push(fields));
  }
  const { base, bot } = await makeServer(t);
  const post = (oid, direction = 'send', body = 'enabled=off&revision=r1', headers = {}, mode = 'browser') =>
    fetch(`${base}/portal/admin/bots/bot/peer/${direction}`, {
      method: 'POST', redirect: 'manual',
      headers: { cookie: portalCookie(oid, mode), 'content-type': 'application/x-www-form-urlencoded', ...headers },
      body,
    });
  assert.equal((await post(USER)).status, 403);
  assert.equal((await post(ADMIN, 'send', undefined, {}, 'no-csrf')).status, 403);
  assert.equal((await post(ADMIN, 'send', undefined, { origin: 'https://other.test' }, 'no-csrf')).status, 403);
  assert.equal((await post(ADMIN, 'invalid')).status, 400);
  assert.equal((await post(ADMIN, 'send', 'enabled=invalid&revision=r1')).status, 400);
  assert.equal((await post(ADMIN, 'send', 'enabled=off')).status, 400);
  assert.equal((await post(ADMIN, 'send', 'enabled=off&revision=stale')).status, 409);
  assert.equal(bot.adminPeerSendEnabled, true);
  assert.equal((await post(ADMIN)).status, 302);
  assert.equal(bot.adminPeerSendEnabled, false);
  assert.equal(bot.adminPeerReceiveEnabled, true);
  assert.equal((await post(ADMIN, 'receive', 'enabled=off&revision=r1')).status, 409);
  assert.equal((await post(ADMIN, 'receive', 'enabled=off&revision=r2')).status, 302);
  assert.equal(bot.adminPeerReceiveEnabled, false);
  assert.equal((await post(ADMIN, 'send', 'enabled=off&enabled=on&revision=r3', {
    origin: base, 'sec-fetch-site': 'same-origin',
  }, 'no-csrf')).status, 302);
  assert.equal(bot.adminPeerSendEnabled, true);
  assert.equal(bot.adminPeerReceiveEnabled, false);
  const changes = logs.filter(entry => entry?.event === 'peer.admin-policy.changed');
  assert.equal(changes.filter(entry => entry.outcome === 'succeeded').length, 3);
  assert.ok(changes.some(entry => entry.reason === 'admin_only' && entry.actorOid === USER));
  assert.ok(changes.some(entry => entry.reason === 'revision_conflict'));
  assert.ok(changes.some(entry => entry.outcome === 'succeeded' && entry.direction === 'receive'
    && entry.botAppId === 'bot' && entry.actorOid === ADMIN && entry.enabled === false && entry.previousEnabled === true));
});

test('Peer controls are absent from owner pages and admin saves fail visibly on storage errors', async t => {
  const { base, bot } = await makeServer(t, { peerWriteFails: true, includeOwnedBot: true });
  const page = (path, oid) => fetch(`${base}/portal/${path}`, { headers: { cookie: portalCookie(oid) } });
  assert.equal((await page('admin/bots', USER)).status, 403);
  const admin = await page('admin/bots', ADMIN);
  assert.equal(admin.status, 200);
  const adminHtml = await admin.text();
  assert.match(adminHtml, /action="\/portal\/admin\/bots\/bot\/peer\/send"/);
  assert.match(adminHtml, /action="\/portal\/admin\/bots\/bot\/peer\/receive"/);
  assert.match(adminHtml, /name="revision" value="r1"/);
  for (const path of ['', 'bots/bot']) {
    const owner = await page(path, USER);
    assert.equal(owner.status, 200);
    assert.doesNotMatch(await owner.text(), /adminPeer(Send|Receive)Enabled|\/peer\/(send|receive)|Admin-only gate/);
  }
  const save = await fetch(`${base}/portal/admin/bots/bot/peer/send`, {
    method: 'POST', headers: { cookie: portalCookie(ADMIN), 'content-type': 'application/x-www-form-urlencoded' },
    body: 'enabled=off&revision=r1',
  });
  assert.equal(save.status, 503);
  assert.match(await save.text(), /Peer policy could not be saved/);
  assert.equal(bot.adminPeerSendEnabled, true);
});

test('Peer routing API is admin-only and persists validated exact-scope config', async (t) => {
  const peerRouting = PeerRoutingStore.memory();
  const { base } = await makeServer(t, { peerRouting });
  const denied = await fetch(`${base}/portal/admin/peer-routing`, {
    headers: { cookie: portalCookie(USER) },
  });
  assert.equal(denied.status, 403);

  const current = await (await fetch(`${base}/portal/admin/peer-routing`, {
    headers: { cookie: portalCookie(ADMIN) },
  })).json();
  const response = await fetch(`${base}/portal/admin/peer-routing`, {
    method: 'PUT',
    headers: {
      'content-type': 'application/json',
      cookie: portalCookie(ADMIN),
    },
    body: JSON.stringify({
      revision: current.revision,
      services: {
        test: {
          url: 'https://twin-peer-sg-test.azurewebsites.net',
          callerOid: '580c33e3-9cf9-4035-b19a-9c7e033adaa7',
        },
      },
      managementServiceKey: 'test',
      conversationRoutes: {
        '19:0401faac028142488c378e9e3973afcc@thread.v2': 'test',
      },
    }),
  });
  assert.equal(response.status, 200);
  const saved = await response.json();
  assert.equal(saved.conversationRoutes['19:0401faac028142488c378e9e3973afcc@thread.v2'], 'test');
});

async function settings(base) {
  const response = await fetch(`${base}/portal/admin/settings?format=json`, {
    headers: { accept: 'application/json', cookie: portalCookie(ADMIN) },
  });
  assert.equal(response.status, 200);
  return response.json();
}

function postPresence(base, oid, body = 'enabled=on&revision=r1', extraHeaders = {}, authMode = 'browser') {
  return fetch(`${base}/portal/bots/bot/presence-notifications`, {
    method: 'POST', redirect: 'manual',
    headers: { cookie: portalCookie(oid, authMode), 'content-type': 'application/x-www-form-urlencoded', ...extraHeaders },
    body,
  });
}

function getPresence(base, oid = USER, botAppId = 'bot') {
  return fetch(`${base}/portal/bots/${botAppId}/presence-notifications`, {
    redirect: 'manual', headers: { accept: 'application/json', ...(oid ? { cookie: portalCookie(oid) } : {}) },
  });
}

test('identity management is admin-only, CSRF-protected, and revision guarded', async t => {
  const writes = [];
  const { base } = await makeServer(t, { identities: {
    snapshot: async () => ({ value: { providers: [], defaultProviderId: null }, revision: 'r1', bindings: [], running: [] }),
    saveCatalog: async (input, revision) => { writes.push({ input, revision }); return { value: input, revision: 'r2' }; },
  } });
  const read = oid => fetch(`${base}/portal/admin/identity?format=json`, { headers: { cookie: portalCookie(oid) } });
  assert.equal((await read(USER)).status, 403);
  assert.equal((await read(ADMIN)).status, 200);
  const post = (extra = {}, mode = 'browser') => fetch(`${base}/portal/admin/identity/catalog`, {
    method: 'POST', redirect: 'manual',
    headers: { cookie: portalCookie(ADMIN, mode), 'content-type': 'application/json', ...extra },
    body: JSON.stringify({ providers: [], defaultProviderId: null }),
  });
  assert.equal((await post()).status, 428);
  assert.equal((await post({ 'if-match': 'r1', origin: 'https://other.example' }, 'no-csrf')).status, 403);
  assert.equal(writes.length, 0);
  assert.equal((await post({ 'if-match': 'r1' })).status, 200);
  assert.equal(writes[0].revision, 'r1');
  const page = await fetch(`${base}/portal/admin/identity`, { headers: { cookie: portalCookie(ADMIN) } });
  assert.equal(page.status, 200);
  const html = await page.text();
  assert.match(html, /Save default without restart/);
  assert.match(html, /providers\/new/);
  assert.doesNotMatch(html, /<textarea|Catalog JSON/);
  const add = await fetch(`${base}/portal/admin/identity/providers/new`, { headers: { cookie: portalCookie(ADMIN) } });
  const form = await add.text();
  assert.equal(add.status, 200);
  assert.match(form, /name="resourceId"/);
  assert.match(form, /name="maxIdentities" type="number"/);
  assert.match(form, /Never blocks creation/);
  assert.doesNotMatch(form, /value="400"/);
  assert.match(form, /does not contact the provider/);
});

async function enablePresence(base) {
  assert.equal((await postSettings(base, { ...await settings(base), presenceNotificationsEnabled: true })).status, 200);
}

test('presence preference is owner-only, revision-guarded and CSRF-protected', async (t) => {
  const presenceChanges = [];
  const { base, bot } = await makeServer(t, { presenceChanges });
  await enablePresence(base);
  presenceChanges.length = 0;
  assert.equal((await postPresence(base, ADMIN)).status, 403);
  assert.equal((await postPresence(base, 'another-user')).status, 403);
  assert.equal((await postPresence(base, USER, 'enabled=on')).status, 400);
  assert.equal((await postPresence(base, USER, 'enabled=invalid&revision=r1')).status, 400);
  assert.equal((await postPresence(base, USER, 'enabled=on&revision=stale')).status, 409);
  assert.equal((await postPresence(base, USER, undefined, {}, 'no-csrf')).status, 403);
  assert.equal((await postPresence(base, USER, undefined, { origin: 'https://other.example' }, 'no-csrf')).status, 403);
  assert.equal(bot.presenceNotificationsEnabled, false);
  assert.deepEqual(presenceChanges, []);
  assert.equal((await postPresence(base, USER, 'enabled=off&enabled=on&revision=r1', {
    origin: base, 'sec-fetch-site': 'same-origin',
  }, 'no-csrf')).status, 302);
  assert.equal(bot.presenceNotificationsEnabled, true);
  assert.deepEqual(presenceChanges, ['bot']);
  assert.equal((await postPresence(base, USER, 'enabled=off&revision=r1')).status, 409);
  assert.equal((await postPresence(base, USER, 'enabled=off&revision=r2')).status, 302);
  assert.equal(bot.presenceNotificationsEnabled, false);
  assert.deepEqual(presenceChanges, ['bot', 'bot']);
  bot.ownerOid = ADMIN;
  assert.equal((await postPresence(base, ADMIN, 'enabled=on&revision=r3')).status, 302);
  assert.equal(bot.presenceNotificationsEnabled, true);
});

test('failed owner presence persistence does not notify the service', async (t) => {
  const presenceChanges = [];
  const { base, bot } = await makeServer(t, { presenceChanges, presenceWriteFails: true });
  await enablePresence(base);
  presenceChanges.length = 0;
  const response = await postPresence(base, USER, undefined, { accept: 'application/json' });
  assert.equal(response.status, 503);
  assert.deepEqual(await response.json(), {
    ok: false, error: 'PRESENCE_UNAVAILABLE',
    message: 'Presence preference could not be confirmed. Reload to check the current setting.',
    enabled: false, adminEnabled: true, revision: 'r1',
  });
  assert.equal(bot.presenceNotificationsEnabled, false);
  assert.deepEqual(presenceChanges, []);
});

test('presence snapshot is fresh, owner-only and available while the admin gate is off', async (t) => {
  let reassign = false;
  let reloads = 0;
  const { base, bot, adminSettings } = await makeServer(t, {
    onRepoReload: (bot) => { reloads++; if (reassign) bot.ownerOid = ADMIN; },
  });
  let gateReads = 0;
  adminSettings.readPresenceNotificationsEnabled = async () => { gateReads++; return false; };
  assert.equal((await getPresence(base, null)).status, 401);
  assert.equal((await getPresence(base, ADMIN)).status, 403);
  assert.equal((await getPresence(base, 'other')).status, 403);
  assert.equal((await getPresence(base, USER, 'missing')).status, 404);
  assert.equal(gateReads, 0);
  bot.presenceNotificationsEnabled = true;
  const response = await getPresence(base);
  assert.equal(response.status, 200);
  assert.equal(response.headers.get('cache-control'), 'no-store');
  assert.deepEqual(await response.json(), { enabled: true, adminEnabled: false, revision: 'r1' });
  assert.equal(gateReads, 1);
  assert.equal(reloads, 4);
  reassign = true;
  assert.equal((await getPresence(base)).status, 403);
  assert.equal((await getPresence(base, ADMIN)).status, 200);
});

test('admin-off rejects owner writes without clearing an enabled preference', async (t) => {
  const presenceChanges = [];
  const { base, bot } = await makeServer(t, { presenceChanges });
  await enablePresence(base);
  assert.equal((await postPresence(base, USER)).status, 302);
  assert.equal((await postSettings(base, { ...await settings(base), presenceNotificationsEnabled: false })).status, 200);
  presenceChanges.length = 0;
  for (const enabled of ['off', 'on']) {
    const response = await postPresence(base, USER, `enabled=${enabled}&revision=r2`, { accept: 'application/json' });
    assert.equal(response.status, 403);
    assert.deepEqual(await response.json(), {
      ok: false, error: 'FEATURE_DISABLED',
      message: 'Presence notifications are disabled by the administrator. Your preference is unchanged.',
      enabled: true, adminEnabled: false, revision: 'r2',
    });
  }
  assert.equal((await postPresence(base, USER, 'enabled=off&revision=r2')).status, 403);
  assert.equal(bot.presenceNotificationsEnabled, true);
  assert.equal(bot.revision, 'r2');
  assert.deepEqual(presenceChanges, []);
});

test('JSON presence saves return revisions and invalid/conflicting writes include current snapshots', async (t) => {
  const { base } = await makeServer(t);
  await enablePresence(base);
  const headers = { accept: 'application/json' };
  const response = await postPresence(base, USER, JSON.stringify({ enabled: true, revision: 'r1' }), {
    ...headers, 'content-type': 'application/json',
  });
  assert.equal(response.status, 200);
  assert.deepEqual(await response.json(), { ok: true, enabled: true, adminEnabled: true, revision: 'r2' });
  for (const [body, status, error] of [
    ['enabled=off&revision=r1', 409, 'REVISION_CONFLICT'],
    ['enabled=invalid&revision=r2', 400, 'INVALID_REQUEST'],
    ['enabled=off', 400, 'INVALID_REQUEST'],
  ]) {
    const failed = await postPresence(base, USER, body, headers);
    assert.equal(failed.status, status);
    const result = await failed.json();
    assert.equal(typeof result.message, 'string');
    delete result.message;
    assert.deepEqual(result, { ok: false, error, enabled: true, adminEnabled: true, revision: 'r2' });
  }
  const forbidden = await postPresence(base, ADMIN, undefined, headers);
  assert.equal(forbidden.status, 403);
  assert.deepEqual(await forbidden.json(), { ok: false, error: 'OWNER_ONLY', message: 'Owner only' });
  assert.equal((await postPresence(base, USER, undefined, { ...headers, cookie: '' })).status, 401);
  assert.equal((await postPresence(base, USER, undefined, headers, 'no-csrf')).status, 403);
});

test('presence write rechecks the admin gate immediately before persistence', async (t) => {
  const { base, bot, adminSettings } = await makeServer(t);
  let reads = 0;
  adminSettings.readPresenceNotificationsEnabled = async () => ++reads === 1;
  const response = await postPresence(base, USER, undefined, { accept: 'application/json' });
  assert.equal(response.status, 403);
  assert.equal((await response.json()).error, 'FEATURE_DISABLED');
  assert.equal(reads, 2);
  assert.equal(bot.presenceNotificationsEnabled, false);
  assert.equal(bot.revision, 'r1');
});

test('gate flips during a write report the saved preference, not a rejected write', async (t) => {
  const { base } = await makeServer(t, {
    onPresenceWrite: async (_bot, adminSettings) => {
      const current = await adminSettings.reload(true);
      await adminSettings.update({ ...current, presenceNotificationsEnabled: false }, current.revision);
    },
  });
  await enablePresence(base);
  const response = await postPresence(base, USER, undefined, { accept: 'application/json' });
  assert.equal(response.status, 200);
  assert.deepEqual(await response.json(), { ok: true, enabled: true, adminEnabled: false, revision: 'r2' });
  assert.deepEqual(await (await getPresence(base)).json(), { enabled: true, adminEnabled: false, revision: 'r2' });
});

test('uncertain write failures return the durable snapshot without claiming no write', async (t) => {
  const { base } = await makeServer(t, {
    onPresenceWrite: async () => { throw new Error('write acknowledged late'); },
  });
  await enablePresence(base);
  const response = await postPresence(base, USER, undefined, { accept: 'application/json' });
  assert.equal(response.status, 503);
  const result = await response.json();
  assert.equal(result.enabled, true);
  assert.equal(result.revision, 'r2');
  assert.doesNotMatch(result.message, /unchanged|not.*saved/i);
  assert.deepEqual(await (await getPresence(base)).json(), { enabled: true, adminEnabled: true, revision: 'r2' });
});

test('presence snapshot read failures return 503 without exposing stale data', async (t) => {
  const { base, adminSettings } = await makeServer(t);
  adminSettings.readPresenceNotificationsEnabled = async () => { throw new Error('read failed'); };
  for (const response of [await getPresence(base), await postPresence(base, USER, undefined, { accept: 'application/json' })]) {
    assert.equal(response.status, 503);
    const body = await response.json();
    assert.equal(body.error, 'PRESENCE_UNAVAILABLE');
    assert.equal(body.ok, false);
    assert.equal('enabled' in body, false);
  }
});

test('global presence gate is admin-only, preserves preferences and older API payloads', async (t) => {
  const presenceChanges = [];
  const { base, bot, adminSettings } = await makeServer(t, { presenceChanges });
  const current = await settings(base);
  assert.equal(current.presenceNotificationsEnabled, false);
  const enabled = { ...current, presenceNotificationsEnabled: true };
  assert.equal((await postSettings(base, enabled, portalCookie(USER))).status, 403);
  assert.equal((await postSettings(base, enabled, portalCookie(ADMIN, 'no-csrf'))).status, 403);
  assert.equal((await postSettings(base, { ...enabled, presenceNotificationsEnabled: 'invalid' })).status, 400);
  assert.deepEqual(presenceChanges, []);
  const response = await postSettings(base, enabled);
  assert.equal(response.status, 200);
  assert.equal((await response.json()).presenceNotificationsEnabled, true);
  assert.equal((await postSettings(base, enabled)).status, 412);
  const olderPayload = await settings(base);
  delete olderPayload.presenceNotificationsEnabled;
  assert.equal((await postSettings(base, olderPayload)).status, 200);
  assert.equal(await adminSettings.readPresenceNotificationsEnabled(), true);
  assert.deepEqual(presenceChanges, ['global']);
  assert.equal((await postPresence(base, USER)).status, 302);
  const ownerPage = () => fetch(`${base}/portal/bots/bot`, { headers: { cookie: portalCookie(USER) } }).then((r) => r.text());
  assert.match(await ownerPage(), /data-presence-disabled hidden/);
  const saved = await settings(base);
  const disabled = await fetch(`${base}/portal/admin/settings`, {
    method: 'POST', redirect: 'manual',
    headers: { cookie: portalCookie(ADMIN), 'content-type': 'application/x-www-form-urlencoded' },
    body: new URLSearchParams({
      revision: saved.revision, agentAuthMode: saved.agentAuthMode,
      botOfflineAutoReply: saved.botOfflineAutoReply, presenceNotificationsEnabled: 'off',
    }),
  });
  assert.equal(disabled.status, 302);
  assert.equal(bot.presenceNotificationsEnabled, true);
  assert.equal(await adminSettings.readPresenceNotificationsEnabled(), false);
  assert.match(await ownerPage(), /data-presence-disabled>Disabled by administrator/);
  assert.match(await ownerPage(), /data-presence-toggle checked disabled/);
  assert.deepEqual(presenceChanges, ['global', 'bot', 'global']);
});

function postSettings(base, body, cookie = portalCookie(ADMIN), extraHeaders = {}) {
  return fetch(`${base}/portal/admin/settings`, {
    method: 'POST', redirect: 'manual',
    headers: { accept: 'application/json', 'content-type': 'application/json', cookie, ...extraHeaders },
    body: JSON.stringify(body),
  });
}

test('retention changes are admin-only, revision guarded and independent of notification gates', async (t) => {
  const retentionChanges = [];
  const presenceChanges = [];
  const { base, adminSettings } = await makeServer(t, { retentionChanges, presenceChanges });
  const current = await settings(base);
  const policy = { retentionDays: 7, maxRecordsPerBot: 50 };
  const body = { ...current, presenceRetention: policy };
  assert.equal((await postSettings(base, body, portalCookie(USER))).status, 403);
  assert.equal((await postSettings(base, body, portalCookie(ADMIN, 'no-csrf'))).status, 403);
  for (const invalid of [null, [], { ...policy, maxRecordsPerBot: '50' }, { ...policy, retentionDays: 0 }, { ...policy, maxRecordsPerBot: 1.5 }]) {
    const response = await postSettings(base, { ...body, presenceRetention: invalid });
    assert.equal(response.status, 400);
    assert.match((await response.json()).message, /Presence retention/);
  }
  assert.deepEqual(retentionChanges, []);
  assert.equal((await postSettings(base, body)).status, 200);
  assert.equal(await adminSettings.readPresenceNotificationsEnabled(), false);
  assert.deepEqual(await adminSettings.readPresenceRetention(), policy);
  assert.equal((await postSettings(base, body)).status, 412);
  assert.equal((await postSettings(base, await settings(base))).status, 200);
  assert.equal((await postSettings(base, { ...await settings(base), presenceRetention: {} })).status, 200);
  const older = await settings(base);
  delete older.presenceRetention;
  assert.equal((await postSettings(base, older)).status, 200);
  assert.deepEqual(await adminSettings.readPresenceRetention(), policy);
  assert.deepEqual(retentionChanges, ['retention']);
  assert.deepEqual(presenceChanges, []);
  const saved = await settings(base);
  const response = await fetch(`${base}/portal/admin/settings`, {
    method: 'POST', redirect: 'manual',
    headers: { cookie: portalCookie(ADMIN), 'content-type': 'application/x-www-form-urlencoded' },
    body: new URLSearchParams({
      revision: saved.revision, agentAuthMode: saved.agentAuthMode,
      botOfflineAutoReply: saved.botOfflineAutoReply,
      presenceRetentionDays: '14',
    }),
  });
  assert.equal(response.status, 302);
  assert.deepEqual(await adminSettings.readPresenceRetention(), { retentionDays: 14, maxRecordsPerBot: 50 });
  assert.deepEqual(retentionChanges, ['retention', 'retention']);
  assert.deepEqual(presenceChanges, []);
  assert.equal((await postSettings(base, { ...await settings(base), presenceRetention: { maxRecordsPerBot: 25 } })).status, 200);
  assert.deepEqual(await adminSettings.readPresenceRetention(), { retentionDays: 14, maxRecordsPerBot: 25 });
  assert.deepEqual(retentionChanges, ['retention', 'retention', 'retention']);
  assert.deepEqual(presenceChanges, []);
  adminSettings.update = async () => { throw new Error('test write failure'); };
  assert.equal((await postSettings(base, { ...await settings(base), presenceRetention: policy })).status, 500);
  assert.deepEqual(retentionChanges, ['retention', 'retention', 'retention']);
});

test('history reads require owner or actual admin, refresh ownership, and validate pagination', async (t) => {
  const calls = [];
  let reassign = false;
  const events = [{ id: 'event', botAppId: 'bot', state: 'online', previousState: 'unknown', confirmedAt: 1 }];
  const { base } = await makeServer(t, {
    onRepoReload: (bot) => { if (reassign) bot.ownerOid = 'new-owner'; },
    presenceHistory: { list: async (id, args) => {
      calls.push([id, args]);
      if (args.cursor === 'invalid') throw new PresenceHistoryCursorError();
      return { events, cursor: 'next' };
    } },
  });
  const get = (oid, suffix = '', bot = 'bot') => fetch(`${base}/portal/bots/${bot}/presence-events${suffix}`, {
    redirect: 'manual', headers: oid ? { cookie: portalCookie(oid) } : {},
  });
  assert.equal((await get(null)).status, 401);
  assert.equal((await get('other')).status, 403);
  assert.equal((await get(ADMIN, '', 'missing')).status, 404);
  assert.deepEqual(calls, []);
  assert.deepEqual(await (await get(USER)).json(), { events, cursor: 'next' });
  assert.deepEqual(calls.at(-1), ['bot', { limit: 25 }]);
  assert.equal((await get(ADMIN, '?limit=100&cursor=next')).status, 200);
  assert.deepEqual(calls.at(-1), ['bot', { limit: 100, cursor: 'next' }]);
  for (const query of ['?limit=0', '?limit=101', '?limit=1.5', '?limit=-1', '?limit=NaN', '?limit=1e2', '?limit=', '?limit=2&limit=3', '?cursor=', '?cursor=x&cursor=y']) {
    assert.equal((await get(USER, query)).status, 400, query);
  }
  assert.equal((await get(USER, '?cursor=invalid')).status, 400);
  reassign = true;
  assert.equal((await get(USER)).status, 403);
  assert.equal((await get('new-owner')).status, 200);
  assert.equal((await get(ADMIN)).status, 200);
});

test('admin settings are admin-only and Teams-tab CSRF protected', async (t) => {
  const { base } = await makeServer(t);
  const current = await settings(base);
  const body = { ...current };

  assert.equal((await postSettings(base, body, portalCookie(USER))).status, 403);
  assert.equal((await postSettings(base, body, portalCookie(ADMIN, 'no-csrf'))).status, 403);
  const allowed = await postSettings(base, body, portalCookie(ADMIN, 'no-csrf'), {
    origin: base, 'sec-fetch-site': 'same-origin',
  });

  assert.equal(allowed.status, 200);
});

test('manifest versions save independently and change downloads only after activation', async t => {
    const { base, bot } = await makeServer(t);
    const original = await settings(base);
    const template = JSON.parse(original.teamsManifestTemplate);
    template.version = '1.2.2';
    template.description.full = 'Live update for {{displayName}}. Powered by https://relay.example.com/portal';
    const api = '/portal/admin/manifest-templates/api';
    const request = (path, body, oid = ADMIN, headers = {}) => fetch(base + api + path, {
      method: body === undefined ? 'GET' : 'POST',
      headers: { cookie: portalCookie(oid), 'content-type': 'application/json', ...headers },
      body: body === undefined ? undefined : JSON.stringify(body),
    });
    assert.equal((await request('', undefined, USER)).status, 403);
    const initial = await (await request('')).json();
    const body = { label: 'Updated links', template: JSON.stringify(template) };
    assert.equal((await request('', body, USER)).status, 403);
    assert.equal((await request('', body, ADMIN, { origin: 'https://evil.example' })).status, 403);
    const savedResponse = await request('', body);
    assert.equal(savedResponse.status, 201);
    const saved = await savedResponse.json();
    assert.equal(saved.id, 'v-1.2.2', 'template version is the Teams version');
    assert.equal((await (await request('')).json()).activeVersionId, initial.activeVersionId);
    assert.deepEqual(await settings(base), original, 'independent saves do not touch other settings');
    assert.equal((await request('', body)).status, 409, 'saved version cannot be overwritten');
    const activation = await request(`/${saved.id}/activate`, { revision: initial.revision });
    assert.equal(activation.status, 200);
    assert.equal((await request(`/${initial.activeVersionId}/activate`, { revision: initial.revision })).status, 412);
    const response = await fetch(`${base}/portal/bots/${bot.botAppId}/teams-zip?confirmed=1`, {
      headers: { cookie: portalCookie(USER) },
    });
    assert.equal(response.status, 200);
    const zip = await JSZip.loadAsync(await response.arrayBuffer());
    const manifest = JSON.parse(await zip.file('manifest.json').async('string'));
    assert.equal(manifest.version, '1.2.2');
    assert.match(response.headers.get('content-disposition'), /Bot-v1\.2\.2\.zip/);
    assert.equal(manifest.id, bot.manifestId);
    assert.equal(manifest.description.full, 'Live update for Bot. Powered by https://relay.example.com/portal');
    const bad = await request('', { label: 'Invalid', template: '{"id":"wrong"}' });
    assert.equal(bad.status, 400);
    assert.equal((await postSettings(base, { ...original, teamsManifestTemplate: JSON.stringify(template) })).status, 400);
    assert.equal((await postSettings(base, original)).status, 200);
    assert.equal((await (await request('')).json()).activeVersionId, saved.id, 'general saves cannot roll back the active version');
});

test('owner and admin availability controls enforce ownership, revision, and admin precedence', async (t) => {
  const kicks = [];
  const target = await makeServer(t, { kicks });
  const formHeaders = { 'content-type': 'application/x-www-form-urlencoded' };

  const denied = await fetch(`${target.base}/portal/bots/bot/disable`, {
    method: 'POST', headers: { ...formHeaders, cookie: portalCookie(ADMIN) },
    body: 'revision=r1', redirect: 'manual',
  });
  assert.equal(denied.status, 403);

  const ownerCsrf = await fetch(`${target.base}/portal/bots/bot/disable`, {
    method: 'POST', headers: { ...formHeaders, cookie: portalCookie(USER, 'no-csrf') },
    body: 'revision=r1', redirect: 'manual',
  });
  assert.equal(ownerCsrf.status, 403);

  const ownerDisabled = await fetch(`${target.base}/portal/bots/bot/disable`, {
    method: 'POST', headers: { ...formHeaders, cookie: portalCookie(USER) },
    body: 'revision=r1', redirect: 'manual',
  });
  assert.equal(ownerDisabled.status, 302);
  assert.equal(target.bot.status, 'disabled');
  assert.equal(target.bot.adminEnabled, null);
  assert.deepEqual(kicks, ['BOT_DISABLED']);

  const adminEnabled = await fetch(`${target.base}/portal/admin/bots/bot/enabled`, {
    method: 'POST', headers: { ...formHeaders, cookie: portalCookie(ADMIN) },
    body: 'override=enabled&revision=r2', redirect: 'manual',
  });
  assert.equal(adminEnabled.status, 302);
  assert.equal(target.bot.status, 'disabled');
  assert.equal(target.bot.adminEnabled, true);
  assert.equal(kicks.length, 1, 'admin enable overrides owner disable without another kick');

  const adminCsrf = await fetch(`${target.base}/portal/admin/bots/bot/enabled`, {
    method: 'POST', headers: { ...formHeaders, cookie: portalCookie(ADMIN, 'no-csrf') },
    body: 'override=disabled&revision=r3', redirect: 'manual',
  });
  assert.equal(adminCsrf.status, 403);

  const stale = await fetch(`${target.base}/portal/admin/bots/bot/enabled`, {
    method: 'POST', headers: { ...formHeaders, cookie: portalCookie(ADMIN) },
    body: 'override=disabled&revision=r1', redirect: 'manual',
  });
  assert.equal(stale.status, 409);

  const ownerEnableResponse = await fetch(`${target.base}/portal/bots/bot/enable`, {
    method: 'POST', headers: { ...formHeaders, cookie: portalCookie(USER) },
    body: 'revision=r3', redirect: 'manual',
  });
  assert.equal(ownerEnableResponse.status, 302);
  assert.equal(target.bot.status, 'active');
  assert.equal(target.bot.adminEnabled, true);
});
