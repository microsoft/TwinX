// Copyright (c) Microsoft Corporation.
// Licensed under the MIT License.

import assert from 'node:assert/strict';
import { createHmac } from 'node:crypto';
import { mkdtemp, rm } from 'node:fs/promises';
import { join } from 'node:path';
import test from 'node:test';
import express from 'express';

import { AdminSettingsStore } from '../dist/portal/admin-settings.js';
import { buildAuth } from '../dist/portal/auth.js';
import { registerManifestEditor } from '../dist/portal/manifest-editor.js';
import { buildPortalRouter } from '../dist/portal/routes.js';
import { resolveBotTeamsAppVersion } from '../dist/portal/teams-zip.js';
import { csrfHeaders, generation, sessionStore } from './fixtures/portal-session.mjs';

test('resolveBotTeamsAppVersion applies bot manifestRevision on top of template version', () => {
  const tpl = JSON.stringify({ version: '1.2.3' });
  assert.equal(resolveBotTeamsAppVersion(tpl, 0), '1.2.3');
  assert.equal(resolveBotTeamsAppVersion(tpl, 2), '1.2.5');
  assert.equal(resolveBotTeamsAppVersion('{bad json', 1), undefined);
  assert.match(resolveBotTeamsAppVersion(undefined, 0) ?? '', /^\d+\.\d+\.\d+$/);
});

test('activating a manifest template notifies connected bots via onActivated callback', async (t) => {
  const dir = await mkdtemp(join(process.cwd(), '.twin-manifest-activate-'));
  t.after(() => rm(dir, { recursive: true, force: true }));
  const store = AdminSettingsStore.local(join(dir, 'portal-settings.json'));
  await store.init(async () => false);

  const activated = [];
  const app = express();
  const router = express.Router();
  router.use((req, _res, next) => {
    req.session = { oid: 'admin-1', upn: 'admin@example.test', name: 'Admin', exp: Date.now() + 60_000 };
    next();
  });
  registerManifestEditor(router, store, {
    isAdmin: () => true,
    publicDir: join(process.cwd(), 'dist', 'public'),
    origin: () => 'http://127.0.0.1',
    onActivated: (version) => { activated.push(version); },
  });
  app.use('/portal', router);

  const server = app.listen(0, '127.0.0.1');
  await new Promise((resolve) => server.once('listening', resolve));
  t.after(() => new Promise((resolve) => server.close(() => resolve())));
  const base = `http://127.0.0.1:${server.address().port}`;

  const state = await (await fetch(`${base}/portal/admin/manifest-templates/api`)).json();
  const nextTpl = JSON.parse(state.defaultTemplate);
  nextTpl.version = '1.9.0';
  const saved = await (await fetch(`${base}/portal/admin/manifest-templates/api`, {
    method: 'POST',
    headers: { 'content-type': 'application/json', origin: 'http://127.0.0.1' },
    body: JSON.stringify({ label: 'Test manifest bump', template: JSON.stringify(nextTpl) }),
  })).json();
  assert.equal(saved.appVersion, '1.9.0');

  const act = await fetch(`${base}/portal/admin/manifest-templates/api/${saved.id}/activate`, {
    method: 'POST',
    headers: { 'content-type': 'application/json', origin: 'http://127.0.0.1' },
    body: JSON.stringify({ revision: state.revision }),
  });
  assert.equal(act.status, 200);
  await new Promise((resolve) => setTimeout(resolve, 20));
  assert.deepEqual(activated, ['1.9.0']);
});

test('portal manifest activation broadcasts teamsAppVersion without advancing bot.updatedAt', async (t) => {
  const dir = await mkdtemp(join(process.cwd(), '.twin-manifest-route-sync-'));
  t.after(() => rm(dir, { recursive: true, force: true }));
  const adminSettings = AdminSettingsStore.local(join(dir, 'portal-settings.json'));
  await adminSettings.init(async () => false);

  const ADMIN = '00000000-0000-4000-8000-000000000002';
  const BOT_ID = '11111111-1111-4111-8111-111111111111';
  const COOKIE_SECRET = 'manifest-sync-test-secret';
  const BOT_UPDATED_AT = 1700000000000;
  const pushed = [];

  const cfg = {
    port: 0, tenantId: 'tenant', appRegClientId: 'app', twinScope: 'twin.connect',
    publicBaseUrl: 'http://127.0.0.1',
    azureSubscriptionId: 'sub', azureResourceGroup: 'rg', azureRegion: 'eastus2',
    runningOnAzure: false, registryDbPath: '', cookieSecret: COOKIE_SECRET,
    uamiClientId: '', admins: [ADMIN], creatorBootstrap: [], settingsPath: '', offlineNotice: true,
  };
  const app = express();
  app.use(express.json());
  app.use('/portal', buildPortalRouter({
    authFactory: (config, hooks) => buildAuth(config, { ...hooks, sessionStore }),
    cfg,
    repo: {
      getByBotAppId: (id) => (id === BOT_ID ? {
        botAppId: BOT_ID, displayName: 'Sync Test Bot', manifestRevision: 2, updatedAt: BOT_UPDATED_AT,
      } : undefined),
      listAll: () => [],
      listByOwner: () => [],
    },
    settings: { get: () => ({ allowedCreators: ['*@example.com'], dbAdmins: [] }) },
    adminSettings,
    users: { upsertSignIn: async () => {}, listAll: () => [] },
    notes: { list: () => [], get: () => null },
    onRegistryChange: () => {},
    getConnectionInfo: () => ({ connected: true }),
    kickBot: () => false,
    sendCommand: () => false,
    listConnectedBotIds: () => [BOT_ID],
    pushBotProfile: (botAppId, profile) => { pushed.push({ botAppId, profile }); return true; },
  }));

  const server = app.listen(0, '127.0.0.1');
  await new Promise((resolve) => server.once('listening', resolve));
  t.after(() => new Promise((resolve) => server.close(() => resolve())));
  const base = `http://127.0.0.1:${server.address().port}`;
  cfg.publicBaseUrl = base;

  const payload = Buffer.from(JSON.stringify({
    oid: ADMIN, upn: 'admin@example.com', name: 'Admin', exp: Date.now() + 60_000, authMode: 'browser', generation,
  }), 'utf8').toString('base64url');
  const mac = createHmac('sha256', COOKIE_SECRET).update(`portal-session-v2:${payload}`).digest('base64url');
  const cookie = `twin_portal_session=${payload}.${mac}`;
  const headers = {
    ...csrfHeaders(cookie, COOKIE_SECRET),
    cookie,
    origin: base,
    'sec-fetch-site': 'same-origin',
    'content-type': 'application/json',
  };

  const state = await (await fetch(`${base}/portal/admin/manifest-templates/api`, { headers })).json();
  const nextTpl = JSON.parse(state.defaultTemplate);
  nextTpl.version = '1.9.0';
  const saved = await (await fetch(`${base}/portal/admin/manifest-templates/api`, {
    method: 'POST', headers,
    body: JSON.stringify({ label: 'Test bump', template: JSON.stringify(nextTpl) }),
  })).json();
  const act = await fetch(`${base}/portal/admin/manifest-templates/api/${saved.id}/activate`, {
    method: 'POST', headers,
    body: JSON.stringify({ revision: state.revision }),
  });
  assert.equal(act.status, 200);
  await new Promise((resolve) => setTimeout(resolve, 20));
  assert.deepEqual(pushed, [{
    botAppId: BOT_ID,
    profile: {
      displayName: 'Sync Test Bot',
      teamsAppVersion: '1.9.2',
      teamsAppUpdateReason: 'manifest',
      updatedAt: BOT_UPDATED_AT,
    },
  }]);
});
