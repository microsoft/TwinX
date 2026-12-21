// Copyright (c) Microsoft Corporation.
// Licensed under the MIT License.

import assert from 'node:assert/strict';
import { createHmac } from 'node:crypto';
import { createServer } from 'node:http';
import { mkdtemp, rm } from 'node:fs/promises';
import { join } from 'node:path';
import test from 'node:test';
import express from 'express';
import { Server as SocketIOServer } from 'socket.io';
import { io as ioClient } from 'socket.io-client';

import { resolvePeerEnabled } from '../dist/config.js';
import { AdminSettingsStore } from '../dist/portal/admin-settings.js';
import { buildAuth } from '../dist/portal/auth.js';
import { buildPortalRouter } from '../dist/portal/routes.js';
import { mountTwinNamespace } from '../dist/relay/ws.js';
import { csrfHeaders, generation, sessionStore } from './fixtures/portal-session.mjs';

const ADMIN = '00000000-0000-4000-8000-000000000031';
const OWNER = '00000000-0000-4000-8000-000000000032';
const BOT_ID = '11111111-1111-4111-8111-111111111131';
const COOKIE_SECRET = 'peer-env-gate-test-secret';

function cookieFor(oid, upn = `${oid}@example.test`) {
  const body = Buffer.from(JSON.stringify({
    oid, upn, name: 'Test User', exp: Date.now() + 60_000, authMode: 'browser', generation,
  })).toString('base64url');
  const mac = createHmac('sha256', COOKIE_SECRET).update('portal-session-v2:' + body).digest('base64url');
  return `twin_portal_session=${body}.${mac}`;
}

async function startFixture(t, { peerEnabled } = {}) {
  const dir = await mkdtemp(join(process.cwd(), '.twin-peer-env-gate-'));
  const cfg = {
    port: 0,
    tenantId: 'tenant-1',
    appRegClientId: 'app-1',
    twinScope: 'twin.connect',
    publicBaseUrl: 'http://127.0.0.1',
    azureSubscriptionId: 'sub',
    azureResourceGroup: 'rg',
    azureRegion: 'eastus2',
    runningOnAzure: false,
    registryDbPath: join(dir, 'registry.json'),
    cookieSecret: COOKIE_SECRET,
    uamiClientId: '',
    admins: [ADMIN],
    creatorBootstrap: [],
    settingsPath: join(dir, 'portal-settings.json'),
    offlineNotice: true,
    ...(peerEnabled === undefined ? {} : { peerEnabled }),
  };
  const adminSettings = AdminSettingsStore.local(cfg.settingsPath);
  await adminSettings.init();
  const bot = {
    manifestId: '22222222-2222-4222-8222-222222222231',
    botAppId: BOT_ID,
    ownerOid: OWNER,
    ownerUpn: 'owner@example.test',
    ownerDisplayName: 'Owner',
    displayName: 'Alpha Bot',
    status: 'active',
    presenceNotificationsEnabled: false,
    adminEnabled: null,
    revision: 'r1',
    adminPeerSendEnabled: true,
    adminPeerReceiveEnabled: true,
    createdAt: 1,
    updatedAt: 1,
    iconColor: null,
    iconOutline: null,
    presetSlug: null,
    provisioningMode: 'auto',
  };
  const repo = {
    reload: async () => {},
    getByBotAppId: (id) => (id === BOT_ID ? bot : null),
    listByOwnerOid: (oid) => (oid === OWNER ? [bot] : []),
    listAll: () => [bot],
    listActive: () => [bot],
    refreshOwnerOnSignIn: async () => {},
  };
  const app = express();
  app.use('/portal', buildPortalRouter({
    authFactory: (c, hooks) => buildAuth(c, { ...hooks, sessionStore }),
    cfg,
    repo,
    settings: {
      get: () => ({ allowedCreators: ['*@example.test'], dbAdmins: [], networkUsers: [OWNER, ADMIN] }),
      addNetworkUser: async () => {},
    },
    adminSettings,
    users: { upsertSignIn: async () => {}, listAll: () => [] },
    onRegistryChange() {},
    getConnectionInfo: () => ({ connected: false, connectedSince: null, ownerUpn: null, caps: [] }),
    kickBot: () => false,
    sendCommand: () => false,
  }));
  const httpServer = createServer(app);
  const io = new SocketIOServer(httpServer, { transports: ['websocket'] });
  mountTwinNamespace(io.of('/twin'), {
    tenantId: cfg.tenantId,
    audience: cfg.appRegClientId,
    requiredScope: cfg.twinScope,
    getLayer: () => ({ adapters: new Map() }),
    repo,
    joseVerifier: async () => ({
      oid: OWNER,
      upn: 'owner@example.test',
      tid: cfg.tenantId,
      aud: cfg.appRegClientId,
      scp: cfg.twinScope,
      exp: Math.floor(Date.now() / 1000) + 3600,
    }),
    peerEnabled: cfg.peerEnabled === true,
    readNetworkUsers: () => [OWNER, ADMIN],
  });
  await new Promise((resolve) => httpServer.listen(0, '127.0.0.1', resolve));
  const base = `http://127.0.0.1:${httpServer.address().port}`;
  cfg.publicBaseUrl = base;
  t.after(async () => {
    await new Promise((resolve) => io.close(() => resolve()));
    await rm(dir, { recursive: true, force: true });
  });
  return { base, adminSettings };
}

async function queryWsEligibility(base) {
  const socket = ioClient(`${base}/twin`, {
    transports: ['websocket'],
    auth: { token: 'test-token', botAppId: BOT_ID },
  });
  try {
    await new Promise((resolve, reject) => {
      socket.once('connect', resolve);
      socket.once('connect_error', reject);
    });
    return await socket.timeout(3_000).emitWithAck('getPeerNetworkEligibility', {});
  } finally {
    socket.close();
  }
}

test('resolvePeerEnabled defaults false and enables only on exact true', () => {
  assert.equal(resolvePeerEnabled({}), false);
  assert.equal(resolvePeerEnabled({ TWIN_PEER_ENABLED: '' }), false);
  assert.equal(resolvePeerEnabled({ TWIN_PEER_ENABLED: 'false' }), false);
  assert.equal(resolvePeerEnabled({ TWIN_PEER_ENABLED: '1' }), false);
  assert.equal(resolvePeerEnabled({ TWIN_PEER_ENABLED: 'TRUE' }), false);
  assert.equal(resolvePeerEnabled({ TWIN_PEER_ENABLED: 'true' }), true);
});

test('Peer UI, opt-in routes, admin Peer controls, and WS eligibility are hidden when TWIN_PEER_ENABLED is unset/false', async t => {
  const { base, adminSettings } = await startFixture(t);
  const ownerCookie = cookieFor(OWNER, 'owner@example.test');
  const adminCookie = cookieFor(ADMIN, 'admin@example.test');

  const homeHtml = await (await fetch(`${base}/portal`, { headers: { cookie: ownerCookie } })).text();
  assert.doesNotMatch(homeHtml, /\?tab=network/);

  const previewHtml = await (await fetch(`${base}/portal/preview/viewer`, { headers: { cookie: adminCookie } })).text();
  assert.doesNotMatch(previewHtml, /\?tab=network/);

  const tabNetwork = await fetch(`${base}/portal?tab=network`, { redirect: 'manual', headers: { cookie: ownerCookie } });
  assert.equal(tabNetwork.status, 404);
  assert.doesNotMatch(await tabNetwork.text(), /Join Peer Network for my account/);

  const joinGet = await fetch(`${base}/portal/peer/join`, { redirect: 'manual', headers: { cookie: ownerCookie } });
  assert.equal(joinGet.status, 404);
  assert.doesNotMatch(await joinGet.text(), /Join Peer Network for my account/);

  const joinPost = await fetch(`${base}/portal/peer/join`, {
    method: 'POST',
    headers: { cookie: ownerCookie, origin: base, 'sec-fetch-site': 'same-origin', ...csrfHeaders(ownerCookie, COOKIE_SECRET) },
    body: new URLSearchParams({ consent: 'yes' }),
  });
  assert.equal(joinPost.status, 404);

  const receptionPost = await fetch(`${base}/portal/network/bots/${BOT_ID}/reception`, {
    method: 'POST',
    headers: { cookie: ownerCookie, origin: base, 'sec-fetch-site': 'same-origin', 'content-type': 'application/json', ...csrfHeaders(ownerCookie, COOKIE_SECRET) },
    body: JSON.stringify({ enabled: true }),
  });
  assert.equal(receptionPost.status, 403);

  const adminBotsHtml = await (await fetch(`${base}/portal/admin/bots`, { headers: { cookie: adminCookie } })).text();
  assert.doesNotMatch(adminBotsHtml, /\?tab=network/);
  assert.doesNotMatch(adminBotsHtml, /\/peer\/send|\/peer\/receive/);

  const adminCreatorsHtml = await (await fetch(`${base}/portal/admin/creators`, { headers: { cookie: adminCookie } })).text();
  assert.doesNotMatch(adminCreatorsHtml, /Network eligibility allowlist|name="networkUsers"/);

  const adminSettingsHtml = await (await fetch(`${base}/portal/admin/settings`, { headers: { cookie: adminCookie } })).text();
  assert.doesNotMatch(adminSettingsHtml, /Let creators join Peer Network|Twin Peer messages|name="peerMessagesEnabled"|name="peerSelfEnrollmentEnabled"/);

  // Saving non-Peer Admin settings still succeeds and preserves stored Peer settings.
  const initial = await adminSettings.reload(true);
  const saveRes = await fetch(`${base}/portal/admin/settings`, {
    method: 'POST',
    redirect: 'manual',
    headers: { cookie: adminCookie, origin: base, 'sec-fetch-site': 'same-origin', ...csrfHeaders(adminCookie, COOKIE_SECRET) },
    body: new URLSearchParams({
      revision: initial.revision,
      botOfflineAutoReply: 'Custom offline notice',
      creatorSelfEnrollmentEnabled: 'off',
      presenceNotificationsEnabled: 'off',
      connectorFallbackEnabled: 'off',
    }),
  });
  assert.equal(saveRes.status, 302);
  const updated = await adminSettings.reload(true);
  assert.equal(updated.botOfflineAutoReply, 'Custom offline notice');
  assert.equal(updated.peerMessagesEnabled, initial.peerMessagesEnabled);

  assert.deepEqual(await queryWsEligibility(base), { ok: true, eligible: false });
});

test('setting peerEnabled=true seamlessly restores Portal Peer UI, opt-in flow, admin Peer controls, and WS eligibility', async t => {
  const { base } = await startFixture(t, { peerEnabled: true });
  const ownerCookie = cookieFor(OWNER, 'owner@example.test');
  const adminCookie = cookieFor(ADMIN, 'admin@example.test');

  const homeHtml = await (await fetch(`${base}/portal`, { headers: { cookie: ownerCookie } })).text();
  assert.match(homeHtml, /\?tab=network/);

  const joinGet = await fetch(`${base}/portal/peer/join`, { headers: { cookie: ownerCookie } });
  assert.equal(joinGet.status, 200);
  assert.match(await joinGet.text(), /Your account has joined/);

  const adminBotsHtml = await (await fetch(`${base}/portal/admin/bots`, { headers: { cookie: adminCookie } })).text();
  assert.match(adminBotsHtml, /\/peer\/send/);

  const adminCreatorsHtml = await (await fetch(`${base}/portal/admin/creators`, { headers: { cookie: adminCookie } })).text();
  assert.match(adminCreatorsHtml, /Network eligibility allowlist/);

  const adminSettingsHtml = await (await fetch(`${base}/portal/admin/settings`, { headers: { cookie: adminCookie } })).text();
  assert.match(adminSettingsHtml, /Let creators join Peer Network/);
  assert.match(adminSettingsHtml, /Twin Peer messages/);

  assert.deepEqual(await queryWsEligibility(base), { ok: true, eligible: true });
});
