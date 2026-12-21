// Copyright (c) Microsoft Corporation.
// Licensed under the MIT License.

import assert from 'node:assert/strict';
import { createHmac } from 'node:crypto';
import { mkdtemp, rm } from 'node:fs/promises';
import { tmpdir } from 'node:os';
import { join } from 'node:path';
import test from 'node:test';
import express from 'express';

import { configureRelayHttp } from '../dist/http.js';
import { AdminSettingsStore } from '../dist/portal/admin-settings.js';
import { buildAuth } from '../dist/portal/auth.js';
import { buildPortalRouter } from '../dist/portal/routes.js';
import { BotsRepo } from '../dist/registry/bots-repo.js';
import { JsonBackend } from '../dist/registry/json-backend.js';
import { TableBackend } from '../dist/registry/table-backend.js';
import {
  USER_BOT_LIMIT_MAX,
  USER_BOT_LIMIT_MIN,
  UserBotLimitValidationError,
  createUserBotLimitsStore,
  normalizeUserBotLimitKey,
  normalizeUserBotLimitValue,
  userBotLimitRowKey,
} from '../dist/registry/user-bot-limits.js';
import { createUsersRepo } from '../dist/registry/users.js';
import { csrfHeaders, generation, sessionStore } from './fixtures/portal-session.mjs';

const ADMIN_OID = '00000000-0000-4000-8000-000000000001';
const USER_OID = '00000000-0000-4000-8000-000000000002';
const PRE_OID = '00000000-0000-4000-8000-000000000003';
const ADMIN_UPN = 'admin@example.test';
const USER_UPN = 'alice@example.test';
const SECRET = 'per-user-bot-limit-test-secret';
const PUBLIC_URL = 'https://relay.example.test';
const ORIGIN_HEADERS = { origin: PUBLIC_URL, 'sec-fetch-site': 'same-origin' };

function portalCookie({ oid, upn, name }) {
  const payload = Buffer.from(JSON.stringify({
    oid, upn, name, exp: Date.now() + 60_000, authMode: 'browser', generation,
  }), 'utf8').toString('base64url');
  const sig = createHmac('sha256', SECRET).update('portal-session-v2:' + payload).digest('base64url');
  return `twin_portal_session=${payload}.${sig}`;
}

function makeBot(index, ownerOid = USER_OID, ownerUpn = USER_UPN) {
  const hex = String(index).padStart(12, '0');
  return {
    ownerOid,
    ownerUpn,
    ownerDisplayName: 'Alice',
    botAppId: `11111111-1111-4111-8111-${hex}`,
    uamiName: '',
    uamiResourceId: '',
    azureBotName: '',
    displayName: `Bot ${index}`,
    manifestId: `22222222-2222-4222-8222-${hex}`,
    iconColor: null,
    iconOutline: null,
    presetSlug: null,
    status: 'active',
    provisioningMode: 'manual',
    createdAt: index,
    updatedAt: index,
  };
}

function manualRegistrationBody(botIndex) {
  const form = new FormData();
  form.set('mode', 'manual');
  form.set('displayName', `New Bot ${botIndex}`);
  form.set('consent', '1');
  form.set('botAppId', `33333333-3333-4333-8333-${String(botIndex).padStart(12, '0')}`);
  return form;
}

async function createPortalFixture(t, { strongCspMode = 'off' } = {}) {
  const dir = await mkdtemp(join(tmpdir(), 'twin-user-bot-limits-'));
  t.after(() => rm(dir, { recursive: true, force: true }));
  const botsPath = join(dir, 'registry.json');
  const settingsPath = join(dir, 'portal-settings.json');
  const backend = new JsonBackend({ botsPath, settingsPath });
  await backend.init();
  const repo = new BotsRepo(backend);
  await repo.init();
  const users = createUsersRepo(backend);
  await users.init();
  const userBotLimits = createUserBotLimitsStore(backend);
  const adminSettings = AdminSettingsStore.local(settingsPath);
  await adminSettings.init();
  if (strongCspMode !== 'off') {
    const current = adminSettings.getCached();
    await adminSettings.update({
      botOfflineAutoReply: current.botOfflineAutoReply,
      strongCspMode,
    }, current.revision);
  }
  const cfg = {
    port: 0,
    tenantId: 'tenant',
    appRegClientId: 'app',
    twinScope: 'twin.connect',
    publicBaseUrl: PUBLIC_URL,
    azureSubscriptionId: 'sub',
    azureResourceGroup: 'rg',
    azureRegion: 'eastus2',
    runningOnAzure: false,
    registryDbPath: botsPath,
    cookieSecret: SECRET,
    uamiClientId: '',
    admins: [ADMIN_OID],
    creatorBootstrap: ['*@example.test'],
    settingsPath,
    offlineNotice: true,
  };
  const app = express();
  configureRelayHttp(app, { getStrongCspConfig: () => adminSettings.getStrongCspConfig() });
  app.use('/portal', buildPortalRouter({
    cfg,
    repo,
    adminSettings,
    userBotLimits,
    users,
    authFactory: (c, hooks) => buildAuth(c, { ...hooks, sessionStore }),
    settings: { get: () => ({ allowedCreators: ['*@example.test'], dbAdmins: [], networkUsers: [] }) },
    getConnectionInfo: () => ({ connected: false, caps: [] }),
    kickBot: () => false,
    sendCommand: () => false,
    onRegistryChange: () => {},
  }));
  const server = app.listen(0, '127.0.0.1');
  await new Promise((resolve) => server.once('listening', resolve));
  t.after(() => new Promise((resolve) => server.close(resolve)));
  const base = `http://127.0.0.1:${server.address().port}`;
  return { dir, base, backend, repo, users, userBotLimits, botsPath, settingsPath };
}

test('validation enforces exact OID/UPN keys (no wildcards) and integer 0..1000 bounds', () => {
  assert.deepEqual(normalizeUserBotLimitKey(`  ${USER_OID.toUpperCase()}  `), { key: USER_OID, kind: 'oid' });
  assert.deepEqual(normalizeUserBotLimitKey('  Alice.Smith@Contoso.Example  '), { key: 'alice.smith@contoso.example', kind: 'upn' });
  assert.deepEqual(normalizeUserBotLimitKey('guest_user#EXT#@contoso.onmicrosoft.com'), {
    key: 'guest_user#ext#@contoso.onmicrosoft.com',
    kind: 'upn',
  });
  for (const badKey of ['', '   ', '*@example.test', 'alice*@example.test', 'a?b@example.test', 'not-a-guid', 'alice@localhost', 'a b@example.test', 'alice@example.test\n', null, 42]) {
    assert.throws(() => normalizeUserBotLimitKey(badKey), UserBotLimitValidationError, `should reject key: ${String(badKey)}`);
  }

  for (const [input, expected] of [
    [USER_BOT_LIMIT_MIN, 0],
    ['0', 0],
    [' 1 ', 1],
    [10, 10],
    ['100', 100],
    [USER_BOT_LIMIT_MAX, 1000],
    ['1000', 1000],
  ]) {
    assert.equal(normalizeUserBotLimitValue(input), expected);
  }
  for (const badLimit of [-1, '-1', 1001, '1001', 1.5, '1.5', '1e2', '10 bots', '', '   ', NaN, Infinity, null, undefined, {}]) {
    assert.throws(() => normalizeUserBotLimitValue(badLimit), UserBotLimitValidationError, `should reject limit: ${String(badLimit)}`);
  }
});

test('JsonBackend persists overrides across restarts and resolves OID over UPN', async (t) => {
  const dir = await mkdtemp(join(tmpdir(), 'twin-json-bot-limits-'));
  t.after(() => rm(dir, { recursive: true, force: true }));
  const opts = { botsPath: join(dir, 'registry.json'), settingsPath: join(dir, 'portal-settings.json') };

  const b1 = new JsonBackend(opts);
  await b1.init();
  const s1 = createUserBotLimitsStore(b1);

  assert.deepEqual(await s1.resolveForUser({ oid: USER_OID, upn: USER_UPN }), { override: null, matchedBy: null });
  await s1.set({ key: USER_UPN.toUpperCase(), limit: 25, updatedBy: ADMIN_UPN });
  assert.equal((await s1.resolveForUser({ oid: USER_OID, upn: USER_UPN })).override?.limit, 25);
  assert.equal((await s1.resolveForUser({ oid: USER_OID, upn: USER_UPN })).matchedBy, 'upn');

  // Adding OID override takes precedence over UPN even when lower.
  await s1.set({ key: USER_OID, limit: 3, updatedBy: ADMIN_UPN });
  const resolved = await s1.resolveForUser({ oid: USER_OID, upn: USER_UPN });
  assert.equal(resolved.matchedBy, 'oid');
  assert.equal(resolved.override?.limit, 3);

  // Simulate process restart with a brand-new JsonBackend instance.
  const b2 = new JsonBackend(opts);
  await b2.init();
  const s2 = createUserBotLimitsStore(b2);
  const loaded = await s2.list();
  assert.equal(loaded.length, 2);
  assert.equal((await s2.resolveForUser({ oid: USER_OID, upn: USER_UPN })).override?.limit, 3);

  // Delete OID -> falls back to UPN; delete UPN -> returns null.
  assert.equal(await s2.remove(USER_OID), true);
  assert.equal(await s2.remove(USER_OID), false);
  assert.equal((await s2.resolveForUser({ oid: USER_OID, upn: USER_UPN })).override?.limit, 25);
  assert.equal(await s2.remove(USER_UPN), true);
  assert.equal((await s2.resolveForUser({ oid: USER_OID, upn: USER_UPN })).override, null);
});

test('TableBackend uses PK=user_bot_limit on instance table, point-reads, encodes RowKeys, and fails closed on non-404', async () => {
  const backend = new TableBackend({ endpoint: 'https://example.table.core.windows.net', tableName: 'registryI2' });
  const entities = new Map();
  const calls = [];
  backend.client = {
    upsertEntity: async (entity, mode) => {
      calls.push(['upsert', entity.partitionKey, entity.rowKey, mode]);
      entities.set(`${entity.partitionKey}|${entity.rowKey}`, { ...entity });
    },
    getEntity: async (pk, rk) => {
      calls.push(['get', pk, rk]);
      const found = entities.get(`${pk}|${rk}`);
      if (!found) throw Object.assign(new Error('Not Found'), { statusCode: 404 });
      return { ...found };
    },
    deleteEntity: async (pk, rk) => {
      calls.push(['delete', pk, rk]);
      if (!entities.delete(`${pk}|${rk}`)) throw Object.assign(new Error('Not Found'), { statusCode: 404 });
    },
    listEntities: ({ queryOptions }) => {
      calls.push(['list', queryOptions?.filter]);
      return (async function* () {
        for (const entity of entities.values()) {
          if (entity.partitionKey === 'user_bot_limit') yield { ...entity };
        }
      })();
    },
  };
  const store = createUserBotLimitsStore(backend);

  const guestUpn = 'guest_user#ext#@contoso.onmicrosoft.com';
  await store.set({ key: guestUpn, limit: 0, updatedBy: ADMIN_UPN });
  await store.set({ key: USER_OID, limit: 42, updatedBy: ADMIN_UPN });

  assert.equal(userBotLimitRowKey(guestUpn, 'upn'), `upn:${encodeURIComponent(guestUpn)}`);
  assert.ok(entities.has(`user_bot_limit|oid:${USER_OID}`));
  assert.ok(entities.has(`user_bot_limit|upn:${encodeURIComponent(guestUpn)}`));
  assert.equal(backend.describe(), 'table:https://example.table.core.windows.net/registryI2');

  // Point-read resolution never scans via listEntities.
  const listCallsBefore = calls.filter(([op]) => op === 'list').length;
  const resolved = await store.resolveForUser({ oid: USER_OID, upn: guestUpn });
  assert.equal(resolved.override?.limit, 42);
  assert.equal(resolved.matchedBy, 'oid');
  assert.equal(calls.filter(([op]) => op === 'list').length, listCallsBefore);

  assert.equal((await store.list()).length, 2);
  assert.equal(await store.remove(USER_OID), true);
  assert.equal(await store.remove(USER_OID), false);
  assert.equal((await store.resolveForUser({ oid: USER_OID, upn: guestUpn })).override?.limit, 0);

  // Non-404 storage errors must propagate (fail closed, never fall back to default).
  for (const statusCode of [403, 429, 503]) {
    const failure = Object.assign(new Error(`HTTP ${statusCode}`), { statusCode });
    backend.client.getEntity = async () => { throw failure; };
    await assert.rejects(store.resolveForUser({ oid: USER_OID, upn: guestUpn }), (err) => err === failure);
  }
});

test('per-user override precedence, 0-limit copy, async JSON 409, and preserving existing bots on lower/clear', async (t) => {
  const previousEnv = process.env.TWIN_ENVIRONMENT;
  delete process.env.TWIN_ENVIRONMENT;
  t.after(() => {
    if (previousEnv === undefined) delete process.env.TWIN_ENVIRONMENT;
    else process.env.TWIN_ENVIRONMENT = previousEnv;
  });

  const { base, backend, repo, userBotLimits } = await createPortalFixture(t);
  const userCookie = portalCookie({ oid: USER_OID, upn: USER_UPN, name: 'Alice' });
  const userHeaders = { cookie: userCookie };
  const userPostHeaders = { ...userHeaders, ...ORIGIN_HEADERS, ...csrfHeaders(userCookie, SECRET) };

  // Seed 10 bots (production default cap).
  for (let i = 1; i <= 10; i++) await backend.upsertBot(makeBot(i));
  await repo.reload();
  assert.equal(repo.listByOwnerOid(USER_OID).length, 10);

  // Default behavior preserved: 10 bots hits default cap on GET and POST (native 302 + async 409 JSON).
  const getAtDefault = await fetch(`${base}/portal/register`, { headers: userHeaders, redirect: 'manual' });
  assert.equal(getAtDefault.status, 302);
  assert.match(decodeURIComponent(getAtDefault.headers.get('location')), /Soft cap reached \(10 bots per user\)\. Deprovision one first\./);

  const postNativeAtDefault = await fetch(`${base}/portal/register`, {
    method: 'POST', headers: userPostHeaders, redirect: 'manual', body: manualRegistrationBody(11),
  });
  assert.equal(postNativeAtDefault.status, 302);
  assert.match(decodeURIComponent(postNativeAtDefault.headers.get('location')), /Soft cap reached \(10 bots per user\)\. Deprovision one first\./);

  const postAsyncAtDefault = await fetch(`${base}/portal/register`, {
    method: 'POST',
    headers: { ...userPostHeaders, Accept: 'application/json', 'X-Twin-Registration': 'async' },
    redirect: 'manual',
    body: manualRegistrationBody(11),
  });
  assert.equal(postAsyncAtDefault.status, 409);
  const asyncJson = await postAsyncAtDefault.json();
  assert.equal(asyncJson.code, 'BOT_LIMIT_REACHED');
  assert.equal(asyncJson.limit, 10);
  assert.equal(asyncJson.ownedCount, 10);
  assert.equal(asyncJson.error, 'Soft cap reached (10 bots per user). Deprovision one first.');

  // Higher UPN override (11) unblocks registration immediately without restart.
  await userBotLimits.set({ key: USER_UPN, limit: 11, updatedBy: ADMIN_UPN });
  const getRaised = await fetch(`${base}/portal/register`, { headers: userHeaders, redirect: 'manual' });
  assert.equal(getRaised.status, 200);
  const postCreated = await fetch(`${base}/portal/register`, {
    method: 'POST',
    headers: { ...userPostHeaders, Accept: 'application/json', 'X-Twin-Registration': 'async' },
    redirect: 'manual',
    body: manualRegistrationBody(11),
  });
  assert.equal(postCreated.status, 201);
  assert.equal(repo.listByOwnerOid(USER_OID).length, 11);

  // Now at 11 -> hits effective limit 11.
  const postAt11 = await fetch(`${base}/portal/register`, {
    method: 'POST',
    headers: { ...userPostHeaders, Accept: 'application/json', 'X-Twin-Registration': 'async' },
    redirect: 'manual',
    body: manualRegistrationBody(12),
  });
  assert.equal(postAt11.status, 409);
  assert.equal((await postAt11.json()).error, 'Soft cap reached (11 bots per user). Deprovision one first.');

  // Lowering via OID override (2) takes precedence over UPN (11) and NEVER deletes existing bots.
  await userBotLimits.set({ key: USER_OID, limit: 2, updatedBy: ADMIN_UPN });
  assert.equal(repo.listByOwnerOid(USER_OID).length, 11);
  const postLowered = await fetch(`${base}/portal/register`, {
    method: 'POST',
    headers: { ...userPostHeaders, Accept: 'application/json', 'X-Twin-Registration': 'async' },
    redirect: 'manual',
    body: manualRegistrationBody(12),
  });
  assert.equal(postLowered.status, 409);
  const loweredBody = await postLowered.json();
  assert.equal(loweredBody.limit, 2);
  assert.equal(loweredBody.ownedCount, 11);
  assert.equal(loweredBody.error, 'Soft cap reached (2 bots per user). Deprovision one first.');

  // Limit 0 blocks registration with distinct copy (no "Deprovision one first") and keeps existing bots.
  await userBotLimits.set({ key: USER_OID, limit: 0, updatedBy: ADMIN_UPN });
  const getZero = await fetch(`${base}/portal/register`, { headers: userHeaders, redirect: 'manual' });
  assert.equal(getZero.status, 302);
  const zeroFlash = decodeURIComponent(getZero.headers.get('location'));
  assert.match(zeroFlash, /Bot registration is disabled for your account \(limit: 0 bots\)/);
  assert.doesNotMatch(zeroFlash, /Deprovision one first/);

  const postZero = await fetch(`${base}/portal/register`, {
    method: 'POST',
    headers: { ...userPostHeaders, Accept: 'application/json', 'X-Twin-Registration': 'async' },
    redirect: 'manual',
    body: manualRegistrationBody(12),
  });
  assert.equal(postZero.status, 409);
  const zeroJson = await postZero.json();
  assert.equal(zeroJson.limit, 0);
  assert.match(zeroJson.error, /Bot registration is disabled for your account \(limit: 0 bots\)/);
  assert.doesNotMatch(zeroJson.error, /Deprovision one first/);
  assert.equal(repo.listByOwnerOid(USER_OID).length, 11);
});

test('admin routes enforce 403 for non-admins, CSRF, 400 validation, Strong CSP, and OID promotion/clear cleanup', async (t) => {
  const { base, users, userBotLimits } = await createPortalFixture(t, { strongCspMode: 'enforce-all' });
  await users.upsertSignIn({ oid: USER_OID, upn: USER_UPN, name: 'Alice' });

  const adminCookie = portalCookie({ oid: ADMIN_OID, upn: ADMIN_UPN, name: 'Admin' });
  const userCookie = portalCookie({ oid: USER_OID, upn: USER_UPN, name: 'Alice' });
  const adminJsonHeaders = {
    cookie: adminCookie,
    ...ORIGIN_HEADERS,
    accept: 'application/json',
    'content-type': 'application/json',
    ...csrfHeaders(adminCookie, SECRET),
  };

  // Non-admin receives 403 on read and mutate (HTML and JSON).
  assert.equal((await fetch(`${base}/portal/admin/users/bot-limits`, { headers: { cookie: userCookie } })).status, 403);
  assert.equal((await fetch(`${base}/portal/admin/users/bot-limit`, {
    method: 'POST',
    headers: {
      cookie: userCookie,
      ...ORIGIN_HEADERS,
      accept: 'application/json',
      'content-type': 'application/json',
      ...csrfHeaders(userCookie, SECRET),
    },
    body: JSON.stringify({ action: 'set', key: USER_OID, limit: 50 }),
  })).status, 403);

  // Missing CSRF rejected with 403 even for admin.
  assert.equal((await fetch(`${base}/portal/admin/users/bot-limit`, {
    method: 'POST',
    headers: { cookie: adminCookie, ...ORIGIN_HEADERS, 'content-type': 'application/json' },
    body: JSON.stringify({ action: 'set', key: USER_OID, limit: 50 }),
  })).status, 403);

  // Invalid inputs rejected cleanly with 400.
  for (const badBody of [
    { action: 'set', key: '*@example.test', limit: 20 },
    { action: 'set', key: USER_OID, limit: -1 },
    { action: 'set', key: USER_OID, limit: 1001 },
    { action: 'set', key: USER_OID, limit: 2.5 },
    { action: 'set', key: USER_OID, limit: 'abc' },
    { action: 'unknown', key: USER_OID, limit: 10 },
  ]) {
    const res = await fetch(`${base}/portal/admin/users/bot-limit`, {
      method: 'POST', headers: adminJsonHeaders, body: JSON.stringify(badBody),
    });
    assert.equal(res.status, 400, `expected 400 for ${JSON.stringify(badBody)}`);
  }

  // Pre-configure override for a user who has never signed in (by email) AND for Alice (by UPN).
  const preRes = await fetch(`${base}/portal/admin/users/bot-limit`, {
    method: 'POST',
    headers: adminJsonHeaders,
    body: JSON.stringify({ action: 'set', key: 'newcomer@example.test', limit: 25 }),
  });
  assert.equal(preRes.status, 200);
  await userBotLimits.set({ key: USER_UPN, limit: 15, updatedBy: ADMIN_UPN });

  // GET /portal/admin/users renders under Strong CSP (enforce-all) with zero inline on*, valid nonces,
  // active overrides card (including newcomer who hasn't signed in), and Alice's row defaulting save to OID.
  const pageRes = await fetch(`${base}/portal/admin/users`, { headers: { cookie: adminCookie, accept: 'text/html' } });
  assert.equal(pageRes.status, 200);
  const csp = pageRes.headers.get('content-security-policy') ?? '';
  assert.ok(csp.includes("require-trusted-types-for 'script'"));
  const html = await pageRes.text();
  assert.doesNotMatch(html, /\son(?:click|change|submit|error|input)=/i, 'Admin Users HTML must not contain inline event handlers');
  assert.match(html, /Per-user bot limit overrides \(2\)/);
  assert.match(html, /newcomer@example\.test/);
  assert.match(html, new RegExp(`name="key" value="${USER_OID}"`));
  assert.match(html, new RegExp(`name="supersedeUpn" value="${USER_UPN}"`));

  // Form POST saving Alice by OID with supersedeUpn cleans up the old UPN entry so later Clear reverts to default.
  const csrf = csrfHeaders(adminCookie, SECRET)['x-twin-csrf'];
  const formSet = new URLSearchParams({
    _csrf: csrf,
    action: 'set',
    key: USER_OID,
    limit: '30',
    supersedeUpn: USER_UPN,
  });
  const formSetRes = await fetch(`${base}/portal/admin/users/bot-limit`, {
    method: 'POST',
    headers: { cookie: adminCookie, ...ORIGIN_HEADERS, 'content-type': 'application/x-www-form-urlencoded' },
    redirect: 'manual',
    body: formSet,
  });
  assert.equal(formSetRes.status, 302);
  assert.equal((await userBotLimits.get(USER_OID))?.limit, 30);
  assert.equal(await userBotLimits.get(USER_UPN), null, 'superseded UPN override should be removed when promoted to OID');

  // Unrelated supersedeUpn belonging to another user must NOT be deleted.
  const unrelatedRes = await fetch(`${base}/portal/admin/users/bot-limit`, {
    method: 'POST',
    headers: adminJsonHeaders,
    body: JSON.stringify({ action: 'set', key: PRE_OID, limit: 5, supersedeUpn: 'newcomer@example.test' }),
  });
  assert.equal(unrelatedRes.status, 200);
  assert.equal((await userBotLimits.get('newcomer@example.test'))?.limit, 25, 'unverified supersedeUpn must not be deleted');

  // Form POST clearing Alice reverts her to default.
  const formClearRes = await fetch(`${base}/portal/admin/users/bot-limit`, {
    method: 'POST',
    headers: { cookie: adminCookie, ...ORIGIN_HEADERS, 'content-type': 'application/x-www-form-urlencoded' },
    redirect: 'manual',
    body: new URLSearchParams({ _csrf: csrf, action: 'clear', key: USER_OID }),
  });
  assert.equal(formClearRes.status, 302);
  assert.equal(await userBotLimits.get(USER_OID), null);

  // Admin JSON read returns remaining overrides cleanly.
  const listRes = await fetch(`${base}/portal/admin/users/bot-limits`, { headers: { cookie: adminCookie } });
  assert.equal(listRes.status, 200);
  const listJson = await listRes.json();
  assert.equal(listJson.ok, true);
  assert.equal(listJson.min, 0);
  assert.equal(listJson.max, 1000);
  assert.equal(listJson.overrides.length, 2);

  // Invalid HTML form submission returns HTTP 400 with error flash.
  const badFormRes = await fetch(`${base}/portal/admin/users/bot-limit`, {
    method: 'POST',
    headers: { cookie: adminCookie, ...ORIGIN_HEADERS, 'content-type': 'application/x-www-form-urlencoded' },
    redirect: 'manual',
    body: new URLSearchParams({ _csrf: csrf, action: 'set', key: USER_OID, limit: '9999' }),
  });
  assert.equal(badFormRes.status, 400);
  assert.match(await badFormRes.text(), /Bot limit must be an integer from 0 to 1000/);

  // Malformed supersedeUpn fails fast with 400 BEFORE mutating storage.
  const badAliasRes = await fetch(`${base}/portal/admin/users/bot-limit`, {
    method: 'POST',
    headers: adminJsonHeaders,
    body: JSON.stringify({ action: 'set', key: USER_OID, limit: 77, supersedeUpn: '*@example.test' }),
  });
  assert.equal(badAliasRes.status, 400);
  assert.equal(await userBotLimits.get(USER_OID), null, 'malformed supersedeUpn must not leave partial write');
});

test('TEST environment preserves 100 default and honors lower/higher overrides and clear back to 100', async (t) => {
  const previousEnv = process.env.TWIN_ENVIRONMENT;
  process.env.TWIN_ENVIRONMENT = 'test';
  t.after(() => {
    if (previousEnv === undefined) delete process.env.TWIN_ENVIRONMENT;
    else process.env.TWIN_ENVIRONMENT = previousEnv;
  });

  const { base, backend, repo, userBotLimits } = await createPortalFixture(t);
  const userCookie = portalCookie({ oid: USER_OID, upn: USER_UPN, name: 'Alice' });
  const headers = { cookie: userCookie };

  for (let i = 1; i <= 100; i++) await backend.upsertBot(makeBot(i));
  await repo.reload();

  // At 100 bots, TEST default cap (100) blocks.
  const atDefault = await fetch(`${base}/portal/register`, { headers, redirect: 'manual' });
  assert.equal(atDefault.status, 302);
  assert.match(decodeURIComponent(atDefault.headers.get('location')), /Soft cap reached \(100 bots per user\)\. Deprovision one first\./);

  // Higher override (150) allows reaching /portal/register.
  await userBotLimits.set({ key: USER_OID, limit: 150, updatedBy: ADMIN_UPN });
  assert.equal((await fetch(`${base}/portal/register`, { headers, redirect: 'manual' })).status, 200);

  // Clearing override reverts back to 100.
  await userBotLimits.remove(USER_OID);
  const reverted = await fetch(`${base}/portal/register`, { headers, redirect: 'manual' });
  assert.equal(reverted.status, 302);
  assert.match(decodeURIComponent(reverted.headers.get('location')), /Soft cap reached \(100 bots per user\)\. Deprovision one first\./);
});
