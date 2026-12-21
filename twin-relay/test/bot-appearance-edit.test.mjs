// Copyright (c) Microsoft Corporation.
// Licensed under the MIT License.

import assert from 'node:assert/strict';
import { createHmac } from 'node:crypto';
import http from 'node:http';
import test from 'node:test';
import express from 'express';
import { DefaultAzureCredential } from '@azure/identity';
import JSZip from 'jszip';
import sharp from 'sharp';

import {
  BOT_DISPLAY_NAME_MAX_LENGTH,
  BotsRepo,
} from '../dist/registry/bots-repo.js';
import { buildPortalRouter } from '../dist/portal/routes.js';
import { AzureOps } from '../dist/portal/azure-ops.js';
import { IdentityManager } from '../dist/identity/manager.js';
import { buildAuth } from '../dist/portal/auth.js';
import { buildTeamsZip, bumpManifestVersion } from '../dist/portal/teams-zip.js';
import { validateTeamsIcon } from '../dist/shared/teams-icon.js';
import { csrfHeaders, generation, sessionStore } from './fixtures/portal-session.mjs';

const OWNER = '00000000-0000-4000-8000-000000000001';
const ADMIN = '00000000-0000-4000-8000-000000000002';
const OTHER = '00000000-0000-4000-8000-000000000003';
const BOT_AUTO = '11111111-1111-4111-8111-111111111111';
const BOT_MANUAL = '22222222-2222-4222-8222-222222222222';
const BOT_PENDING = '33333333-3333-4333-8333-333333333333';
const COOKIE_SECRET = 'bot-appearance-edit-test-secret';

class ConcurrencyMemoryBackend {
  rows = [];
  writes = 0;
  revisions = 0;
  failNextUpsert = null;

  describe() { return 'memory:test'; }
  async init() {}
  async loadBots() { return this.rows.map((r) => ({ ...r })); }
  async upsertBot(row, expectedRevision) {
    if (this.failNextUpsert) {
      const err = this.failNextUpsert;
      this.failNextUpsert = null;
      throw err;
    }
    const idx = this.rows.findIndex((r) => r.botAppId === row.botAppId);
    if (expectedRevision && (idx < 0 || this.rows[idx].revision !== expectedRevision)) {
      throw Object.assign(new Error('PreconditionFailed'), { statusCode: 412 });
    }
    this.writes += 1;
    const revision = `etag-${++this.revisions}`;
    const stored = { ...row, revision };
    if (idx < 0) this.rows.push(stored);
    else this.rows[idx] = stored;
    return revision;
  }
  async deleteBot(botAppId) { this.rows = this.rows.filter((r) => r.botAppId !== botAppId); }
  async loadSetting() { return []; }
  async saveSetting() {}
  async loadUsers() { return []; }
  async upsertUser() {}
  async loadNotes() { return []; }
  async upsertNote() {}
  async close() {}
}

function browserCookie(oid, upn = 'user@example.com', name = 'Test User') {
  const payload = { oid, upn, name, exp: Date.now() + 60_000, authMode: 'browser', generation };
  const body = Buffer.from(JSON.stringify(payload), 'utf8').toString('base64url');
  const mac = createHmac('sha256', COOKIE_SECRET).update(`portal-session-v2:${body}`).digest('base64url');
  return `twin_portal_session=${body}.${mac}`;
}

async function makeColorPng(rgb = { r: 10, g: 120, b: 240 }) {
  return sharp({
    create: { width: 256, height: 192, channels: 4, background: { ...rgb, alpha: 1 } },
  }).png().toBuffer();
}

async function makeOutlinePng(inset = 12) {
  const width = 48;
  const height = 48;
  const raw = Buffer.alloc(width * height * 4, 0);
  for (let y = inset; y < width - inset; y++) {
    for (let x = inset; x < width - inset; x++) {
      const i = (y * width + x) * 4;
      raw[i] = 255; raw[i + 1] = 255; raw[i + 2] = 255; raw[i + 3] = 255;
    }
  }
  return sharp(raw, { raw: { width, height, channels: 4 } }).png().toBuffer();
}

async function makeOpaquePng() {
  return sharp({
    create: { width: 32, height: 32, channels: 4, background: { r: 255, g: 255, b: 255, alpha: 1 } },
  }).png().toBuffer();
}

async function startPortal(repo, overrides = {}) {
  const cfg = {
    port: 0,
    tenantId: 'tenant',
    appRegClientId: 'app',
    twinScope: 'twin.connect',
    publicBaseUrl: 'http://127.0.0.1',
    azureSubscriptionId: 'subscription',
    azureResourceGroup: 'resource-group',
    azureRegion: 'eastus2',
    runningOnAzure: false,
    registryDbPath: '',
    cookieSecret: COOKIE_SECRET,
    uamiClientId: '',
    admins: [ADMIN],
    creatorBootstrap: [],
    settingsPath: '',
    offlineNotice: true,
  };
  let registryChanges = 0;
  const pushedProfiles = [];
  const azureUpdates = [];

  const app = express();
  app.use(express.json({ limit: '4mb' }));
  app.use('/portal', buildPortalRouter({
    authFactory: (config, hooks) => buildAuth(config, { ...hooks, sessionStore }),
    cfg,
    repo,
    settings: { get: () => ({ allowedCreators: ['*@example.com'], dbAdmins: [] }) },
    adminSettings: {
      getCached: () => ({ peerSelfEnrollmentEnabled: false }),
      reload: async () => ({ presenceNotificationsEnabled: false }),
      readTeamsManifestTemplate: async () => overrides.manifestTemplate ?? JSON.stringify({
        $schema: 'https://developer.microsoft.com/json-schemas/teams/v1.30/MicrosoftTeams.schema.json',
        manifestVersion: '1.30',
        version: '1.2.11',
        id: '{{manifestId}}',
        developer: {
          name: '{{ownerName}}',
          websiteUrl: 'https://relay.example.com/portal',
          privacyUrl: 'https://relay.example.com/portal',
          termsOfUseUrl: 'https://relay.example.com/portal',
        },
        name: { short: '{{displayNameShort}}', full: "{{displayName}} ({{ownerName}}'s Twin)" },
        description: { short: 'Short', full: 'Full' },
        icons: { color: 'color.png', outline: 'outline.png' },
        accentColor: '#4F6BED',
        bots: [{ botId: '{{botId}}', scopes: ['personal', 'team', 'groupChat'] }],
        validDomains: ['{{botHostname}}'],
      }),
    },
    users: { upsertSignIn: async () => {}, listAll: () => [] },
    notes: { list: () => [], get: () => null },
    onRegistryChange: () => { registryChanges += 1; },
    getConnectionInfo: () => ({ connected: true, connectedSince: 1, ownerUpn: 'owner@example.com', agentVersion: '0.7.97', machineName: null, caps: [], lastSeenAt: 1 }),
    kickBot: () => false,
    sendCommand: () => false,
    pushBotProfile: (botAppId, profile) => { pushedProfiles.push({ botAppId, profile }); return true; },
    azureOperations: {
      createUami: async () => { throw new Error('unused'); },
      assignIdentityToThisWebApp: async () => {},
      createAzureBot: async () => { throw new Error('unused'); },
      enableTeamsChannel: async () => {},
      refreshUamiActivityWithRetry: async () => ({ ok: true, clientId: '', attempts: 1 }),
      deleteAzureBot: async () => {},
      deleteUami: async () => {},
      unassignIdentityFromThisWebApp: async () => {},
      refreshUamiActivity: async () => ({ ok: true, clientId: '' }),
      updateAzureBot: overrides.updateAzureBot ?? (async (input) => {
        azureUpdates.push(input);
        return { previousDisplayName: 'Old Azure Name', previousIconUrl: 'https://cdn.example/old.png' };
      }),
    },
    ...overrides.routerDeps,
  }));

  const server = http.createServer(app);
  await new Promise((resolve) => server.listen(0, '127.0.0.1', resolve));
  const { port } = server.address();
  const baseUrl = `http://127.0.0.1:${port}`;
  cfg.publicBaseUrl = baseUrl;

  return {
    baseUrl,
    get registryChanges() { return registryChanges; },
    pushedProfiles,
    azureUpdates,
    close: () => new Promise((resolve) => server.close(resolve)),
  };
}

async function postEdit(baseUrl, botAppId, cookie, form, extraHeaders = {}) {
  return fetch(`${baseUrl}/portal/bots/${botAppId}/edit`, {
    method: 'POST',
    headers: {
      cookie,
      origin: baseUrl,
      'sec-fetch-site': 'same-origin',
      ...csrfHeaders(cookie, COOKIE_SECRET),
      ...extraHeaders,
    },
    body: form,
    redirect: 'manual',
  });
}

async function seedRepo() {
  const backend = new ConcurrencyMemoryBackend();
  const repo = new BotsRepo(backend);
  await repo.init();
  await repo.create({
    ownerOid: OWNER,
    ownerUpn: 'owner@example.com',
    ownerDisplayName: 'Owner Example',
    botAppId: BOT_AUTO,
    uamiName: 'uami-owner',
    uamiResourceId: '/subscriptions/subscription/resourceGroups/resource-group/providers/Microsoft.ManagedIdentity/userAssignedIdentities/uami-owner',
    azureBotName: 'bot-owner',
    azureBotResourceId: '/subscriptions/subscription/resourceGroups/resource-group/providers/Microsoft.BotService/botServices/bot-owner',
    displayName: 'Original Auto Bot',
    manifestId: 'aaaaaaaa-aaaa-4aaa-8aaa-aaaaaaaaaaaa',
    presetSlug: 'high-voltage',
    status: 'active',
    provisioningMode: 'auto',
  });
  await repo.create({
    ownerOid: OWNER,
    ownerUpn: 'owner@example.com',
    ownerDisplayName: 'Owner Example',
    botAppId: BOT_MANUAL,
    uamiName: 'uami-manual',
    uamiResourceId: '',
    azureBotName: 'bot-manual',
    displayName: 'Manual Bot',
    manifestId: 'bbbbbbbb-bbbb-4bbb-8bbb-bbbbbbbbbbbb',
    status: 'active',
    provisioningMode: 'manual',
  });
  await repo.create({
    ownerOid: OWNER,
    ownerUpn: 'owner@example.com',
    ownerDisplayName: 'Owner Example',
    botAppId: BOT_PENDING,
    uamiName: 'uami-pending',
    uamiResourceId: '',
    azureBotName: 'bot-pending',
    displayName: 'Pending Bot',
    manifestId: 'cccccccc-cccc-4ccc-8ccc-cccccccccccc',
    status: 'pending',
    provisioningMode: 'auto',
  });
  return { backend, repo };
}

test('managed retirement stops on App Service 04606 and resumes only after repair and reconfirmation', async t => {
  const cfg = { azureSubscriptionId: 'subscription', azureResourceGroup: 'resource-group' };
  const azure = new AzureOps(cfg);
  const site = '/subscriptions/subscription/resourceGroups/resource-group/providers/Microsoft.Web/sites/relay';
  t.mock.method(azure, 'thisWebAppPath', async () => site);
  t.mock.method(DefaultAzureCredential.prototype, 'getToken', async () => ({ token: 'unit-test', expiresOnTimestamp: 1 }));
  const { repo, fields, get, post, url } = await retirementFixture(t, BOT_AUTO, azure, repo => new IdentityManager({
    binding: async () => null, catalog: async () => ({ value: { providers: [] } }),
  }, cfg, azure, repo));
  const bot = repo.getByBotAppId(BOT_AUTO);
  const submit = { ...fields, step: 'retire', confirmName: bot.displayName };
  const remove = () => post({ ...submit, revision: repo.getByBotAppId(BOT_AUTO).revision });
  const request = fetch;
  const bindings = { [bot.uamiResourceId]: {}, '/other-identity': {} };
  const calls = [];
  let rejection = { Code: 'BadRequest', Details: [{ Message: 'private details' }, { ErrorEntity: { ExtendedCode: '04606' } }] };
  t.mock.method(globalThis, 'fetch', async (target, options) => {
    if (target === url) return request(target, options);
    const path = new URL(target).pathname;
    calls.push([options.method, path, options.body && JSON.parse(options.body)]);
    if (options.method === 'DELETE') return new Response(null, { status: 204 });
    if (options.method === 'PATCH') {
      if (rejection) return Response.json(rejection, { status: 400 });
      delete bindings[bot.uamiResourceId];
    }
    return Response.json({ identity: { type: 'SystemAssigned, UserAssigned', userAssignedIdentities: bindings } });
  });

  const blocked = await remove();
  assert.equal(blocked.status, 500);
  const page = await blocked.text();
  assert.match(page, /04606.*administrator/);
  assert.doesNotMatch(page, /private details|subscriptions/);
  assert.equal(repo.getByBotAppId(BOT_AUTO).status, 'deprovisioning');
  assert.equal((await post(submit)).status, 409);
  assert.match(await (await get()).text(), /value="removed" selected/);
  assert.deepEqual(calls, [['GET', site, undefined], ['PATCH', site, {
    identity: { type: 'SystemAssigned, UserAssigned', userAssignedIdentities: { [bot.uamiResourceId]: null } },
  }]]);

  rejection = { error: { code: 'BadRequest', message: 'unrelated 04606', details: [{ code: '04607' }] } };
  const other = await remove();
  assert.equal(other.status, 500);
  assert.match(await other.text(), /Check the current resource and bot status/);
  assert.deepEqual(calls.slice(2), calls.slice(0, 2));

  rejection = { error: { code: 'BadRequest', details: [{ code: '04606' }] } };
  const wrapped = await remove();
  assert.equal(wrapped.status, 500);
  assert.match(await wrapped.text(), /04606.*administrator/);
  assert.deepEqual(calls.slice(4), calls.slice(0, 2));

  rejection = null;
  const retry = await remove();
  assert.equal(retry.status, 303);
  assert.match(await (await get()).text(), /Registration removed/);
  assert.deepEqual(calls.slice(6).map(([method, path]) => [method, path]), [
    ['GET', site], ['PATCH', site], ['GET', site], ['DELETE', bot.azureBotResourceId], ['DELETE', bot.uamiResourceId],
  ]);
  assert.equal(repo.getByBotAppId(BOT_AUTO), null);
});

async function retirementFixture(t, botAppId, azureOperations = {}, makeIdentities) {
  const { backend, repo } = await seedRepo();
  const calls = [];
  const portal = await startPortal(repo, { routerDeps: {
    identities: makeIdentities?.(repo),
    kickBot: (id, reason) => calls.push([id, reason]),
    azureOperations: azureOperations instanceof AzureOps ? azureOperations : {
      unassignIdentityFromThisWebApp: async () => calls.push('detach'),
      deleteAzureBot: async () => calls.push('delete bot'),
      deleteUami: async () => calls.push('delete identity'),
      ...azureOperations,
    },
  } });
  t.after(portal.close);
  const url = `${portal.baseUrl}/portal/bots/${botAppId}/retire`;
  const bot = repo.getByBotAppId(botAppId);
  const fields = { botAppId, revision: bot.revision, personal: 'removed', teams: 'absent', chats: 'removed' };
  const get = (oid = OWNER) => fetch(url, { headers: { cookie: browserCookie(oid) } });
  const post = (values, oid = OWNER, target = url) => {
    const cookie = browserCookie(oid);
    return fetch(target, {
      method: 'POST', redirect: 'manual', headers: { cookie, origin: portal.baseUrl, 'sec-fetch-site': 'same-origin' },
      body: new URLSearchParams({ _csrf: csrfHeaders(cookie, COOKIE_SECRET)['x-twin-csrf'], ...values }),
    });
  };
  return { backend, repo, calls, url, fields, get, post };
}

test('retirement checks and confirmation reject stale, unauthorized and unresolved requests before disconnect', async t => {
  const { backend, calls, fields, url, get, post } = await retirementFixture(t, BOT_AUTO);
  const writes = backend.writes;
  const complete = { ...fields, step: 'retire', confirmName: 'Original Auto Bot' };
  assert.equal((await get(OTHER)).status, 403);
  assert.equal((await post(complete, OTHER)).status, 403);
  assert.equal((await post({}, OWNER, new URL('deprovision', url))).status, 404);
  assert.equal((await post({ ...complete, _csrf: '' })).status, 403);
  assert.equal((await post({})).status, 409);
  assert.equal((await post({ ...complete, botAppId: BOT_MANUAL })).status, 409);
  assert.equal((await post({ ...complete, revision: 'stale' })).status, 409);
  assert.equal((await post({ ...complete, chats: 'invalid', override: 'accept' })).status, 409);
  assert.equal((await post({ ...complete, confirmName: 'original auto bot' })).status, 400);
  assert.equal((await post({ ...complete, teams: 'failed' })).status, 400);
  assert.equal((await post({ ...complete, personal: 'unknown' })).status, 400);
  assert.equal((await post({ ...complete, chats: 'unknown', override: 'accept' }, ADMIN)).status, 403);
  assert.equal(backend.writes, writes);
  assert.deepEqual(calls, []);
});

test('owner can retry checks, override unresolved Teams items and revisit the manual retirement receipt', async t => {
  const { repo, calls, url, fields, get, post } = await retirementFixture(t, BOT_MANUAL);
  const detail = await fetch(url.slice(0, -'/retire'.length), { headers: { cookie: browserCookie(OWNER) } });
  assert.ok((await detail.text()).includes(`href="${new URL(url).pathname}"`));
  const preview = await (await get()).text();
  assert.ok(preview.includes(`action="${new URL(url).pathname}"`));
  assert.match(preview, /Manual Bot/);
  assert.match(preview, /<b>Manual<\/b>/);
  assert.match(preview, /name="personal"[\s\S]*name="teams"[\s\S]*name="chats"/);
  assert.doesNotMatch(preview, /name="confirmName"/);
  const pending = { ...fields, teams: 'failed', chats: 'unknown' };
  const review = await (await post({ ...pending, step: 'review' })).text();
  assert.ok(review.includes(`action="${new URL(url).pathname}"`));
  assert.match(review, /type="checkbox" name="override" value="accept" required/);
  assert.match(review, /name="confirmName" required/);
  const retry = await (await post({ ...pending, step: 'edit' })).text();
  assert.match(retry, /value="failed" selected/);
  assert.equal((await post({ ...pending, step: 'retire', override: 'accept' })).status, 400);
  assert.deepEqual(calls, []);
  const submit = { ...pending, step: 'retire', override: 'accept', confirmName: 'Manual Bot' };
  const result = await post(submit);
  assert.equal(result.status, 303);
  assert.equal(new URL(result.headers.get('location'), url).href, url);
  assert.equal(repo.getByBotAppId(BOT_MANUAL), null);
  const receipt = await (await get()).text();
  assert.match(receipt, /Owner-confirmed removal/);
  assert.match(receipt, /Removal failed/);
  assert.match(receipt, /Unverified \/ manual follow-up/);
  assert.match(receipt, /Owner override/);
  assert.doesNotMatch(receipt, /name="confirmName"/);
  assert.equal((await get(OTHER)).status, 403);
  assert.equal((await post(submit)).status, 404);
  assert.deepEqual(calls, [[BOT_MANUAL, 'DEPROVISIONED']]);
});

test('resolved managed retirement preserves admin access and reports the actual reviewer', async t => {
  const { calls, fields, get, post } = await retirementFixture(t, BOT_AUTO);
  const review = await (await post({ ...fields, step: 'review' }, ADMIN)).text();
  assert.doesNotMatch(review, /name="override"/);
  assert.deepEqual(calls, []);
  const response = await post({ ...fields, step: 'retire', confirmName: 'Original Auto Bot' }, ADMIN);
  assert.equal(response.status, 303);
  assert.deepEqual(calls, [[BOT_AUTO, 'DEPROVISIONED'], 'detach', 'delete bot', 'delete identity']);
  const receipt = await (await get()).text();
  assert.match(receipt, /Admin-confirmed removal/);
  assert.doesNotMatch(receipt, /Owner-confirmed removal/);
});

test('failed Azure retirement does not publish a successful receipt', async t => {
  const { repo, fields, get, post } = await retirementFixture(t, BOT_AUTO, {
    deleteAzureBot: async () => { throw new Error('Azure unavailable'); },
  });
  assert.equal((await post({ ...fields, step: 'retire', confirmName: 'Original Auto Bot' })).status, 500);
  assert.equal(repo.getByBotAppId(BOT_AUTO).status, 'deprovisioning');
  const incomplete = await (await get()).text();
  assert.match(incomplete, /value="removed" selected/);
  assert.doesNotMatch(incomplete, /Registration removed/);
});

test('bumpManifestVersion increments patch monotonically across bot edits and template bumps', () => {
  assert.equal(bumpManifestVersion('1.2.11', 0), '1.2.11');
  assert.equal(bumpManifestVersion('1.2.11', 1), '1.2.12');
  assert.equal(bumpManifestVersion('1.2.11', 3), '1.2.14');
  assert.equal(bumpManifestVersion('1.3.0', 2), '1.3.2');
});

test('authorization: owner and admin can access and edit; other user gets 403; pending bot gets 409', async () => {
  const { repo } = await seedRepo();
  const portal = await startPortal(repo);
  try {
    // Non-owner cannot view edit page, outline icon, or submit edit.
    const otherCookie = browserCookie(OTHER, 'other@example.com', 'Other');
    const getOther = await fetch(`${portal.baseUrl}/portal/bots/${BOT_AUTO}/edit`, { headers: { cookie: otherCookie } });
    assert.equal(getOther.status, 403);

    const iconOther = await fetch(`${portal.baseUrl}/portal/bots/${BOT_AUTO}/icon/outline`, { headers: { cookie: otherCookie } });
    assert.equal(iconOther.status, 403);

    const botBefore = repo.getByBotAppId(BOT_AUTO);
    const otherForm = new FormData();
    otherForm.set('displayName', 'Hijacked Name');
    otherForm.set('revision', botBefore.revision);
    otherForm.set('iconMode-edit', 'keep');
    const postOther = await postEdit(portal.baseUrl, BOT_AUTO, otherCookie, otherForm);
    assert.equal(postOther.status, 403);
    assert.equal(repo.getByBotAppId(BOT_AUTO).displayName, 'Original Auto Bot');
    assert.equal(portal.azureUpdates.length, 0);

    // Pending bot rejected with 409.
    const ownerCookie = browserCookie(OWNER, 'owner@example.com', 'Owner Example');
    const pendingRes = await fetch(`${portal.baseUrl}/portal/bots/${BOT_PENDING}/edit`, { headers: { cookie: ownerCookie } });
    assert.equal(pendingRes.status, 409);

    // Admin can open edit page and save (also verifies JSON fetch contract + CSRF gate).
    const adminCookie = browserCookie(ADMIN, 'admin@example.com', 'Admin');
    const getAdmin = await fetch(`${portal.baseUrl}/portal/bots/${BOT_AUTO}/edit`, { headers: { cookie: adminCookie } });
    assert.equal(getAdmin.status, 200);
    const editHtml = await getAdmin.text();
    assert.match(editHtml, /<noscript>/);
    assert.match(editHtml, /Accept: 'application\/json'/);

    // Missing CSRF header is rejected with 403 before touching storage.
    const noCsrfForm = new FormData();
    noCsrfForm.set('displayName', 'No CSRF Bot');
    noCsrfForm.set('revision', botBefore.revision);
    noCsrfForm.set('iconMode-edit', 'keep');
    const noCsrfRes = await fetch(`${portal.baseUrl}/portal/bots/${BOT_AUTO}/edit`, {
      method: 'POST',
      headers: { cookie: adminCookie, origin: portal.baseUrl, 'sec-fetch-site': 'same-origin' },
      body: noCsrfForm,
      redirect: 'manual',
    });
    assert.equal(noCsrfRes.status, 403);
    assert.equal(repo.getByBotAppId(BOT_AUTO).displayName, 'Original Auto Bot');

    const adminForm = new FormData();
    adminForm.set('displayName', 'Admin Renamed Bot');
    adminForm.set('revision', botBefore.revision);
    adminForm.set('iconMode-edit', 'keep');
    const postAdmin = await postEdit(portal.baseUrl, BOT_AUTO, adminCookie, adminForm, { accept: 'application/json' });
    assert.equal(postAdmin.status, 200);
    const adminJson = await postAdmin.json();
    assert.equal(adminJson.status, 'succeeded');
    assert.match(adminJson.redirect, /^\/portal\/bots\//);
    assert.equal(repo.getByBotAppId(BOT_AUTO).displayName, 'Admin Renamed Bot');
  } finally {
    await portal.close();
  }
});

test('validation: display name 30/31 boundary, empty upload, invalid images, and opaque outline are rejected cleanly', async () => {
  const { repo } = await seedRepo();
  const portal = await startPortal(repo);
  const ownerCookie = browserCookie(OWNER, 'owner@example.com', 'Owner Example');
  try {
    const current = repo.getByBotAppId(BOT_MANUAL);

    // 31 chars rejected with 400.
    const tooLong = new FormData();
    tooLong.set('displayName', 'a'.repeat(BOT_DISPLAY_NAME_MAX_LENGTH + 1));
    tooLong.set('revision', current.revision);
    tooLong.set('iconMode-edit', 'keep');
    const res31 = await postEdit(portal.baseUrl, BOT_MANUAL, ownerCookie, tooLong);
    assert.equal(res31.status, 400);
    assert.match(await res31.text(), /30 characters or fewer/);

    // Blank name rejected.
    const blank = new FormData();
    blank.set('displayName', '   ');
    blank.set('revision', current.revision);
    blank.set('iconMode-edit', 'keep');
    const resBlank = await postEdit(portal.baseUrl, BOT_MANUAL, ownerCookie, blank);
    assert.equal(resBlank.status, 400);

    // Upload mode with no files rejected.
    const emptyUpload = new FormData();
    emptyUpload.set('displayName', current.displayName);
    emptyUpload.set('revision', current.revision);
    emptyUpload.set('iconMode-edit', 'upload');
    const resEmpty = await postEdit(portal.baseUrl, BOT_MANUAL, ownerCookie, emptyUpload);
    assert.equal(resEmpty.status, 400);

    // Non-image upload rejected.
    const badImage = new FormData();
    badImage.set('displayName', current.displayName);
    badImage.set('revision', current.revision);
    badImage.set('iconMode-edit', 'upload');
    badImage.set('iconColor', new Blob([Buffer.from('not an image')], { type: 'image/png' }), 'bad.png');
    const resBad = await postEdit(portal.baseUrl, BOT_MANUAL, ownerCookie, badImage);
    assert.equal(resBad.status, 400);

    // Opaque outline rejected.
    const opaqueOutline = new FormData();
    opaqueOutline.set('displayName', current.displayName);
    opaqueOutline.set('revision', current.revision);
    opaqueOutline.set('iconMode-edit', 'upload');
    opaqueOutline.set('iconOutline', new Blob([await makeOpaquePng()], { type: 'image/png' }), 'opaque.png');
    const resOpaque = await postEdit(portal.baseUrl, BOT_MANUAL, ownerCookie, opaqueOutline);
    assert.equal(resOpaque.status, 400);
    assert.match(await resOpaque.text(), /transparent/i);

    // Nothing mutated on any failed validation.
    const afterFailed = repo.getByBotAppId(BOT_MANUAL);
    assert.equal(afterFailed.displayName, 'Manual Bot');
    assert.equal(afterFailed.manifestRevision, 0);

    // Exactly 30 chars accepted.
    const exact30 = 'b'.repeat(BOT_DISPLAY_NAME_MAX_LENGTH);
    const okForm = new FormData();
    okForm.set('displayName', exact30);
    okForm.set('revision', current.revision);
    okForm.set('iconMode-edit', 'keep');
    const res30 = await postEdit(portal.baseUrl, BOT_MANUAL, ownerCookie, okForm);
    assert.equal(res30.status, 302);
    assert.equal(repo.getByBotAppId(BOT_MANUAL).displayName, exact30);
    assert.equal(repo.getByBotAppId(BOT_MANUAL).manifestRevision, 1);
  } finally {
    await portal.close();
  }
});

test('name-only, icon-only, combined, and no-op updates preserve identity, bump version, update ZIP, and push live sync', async () => {
  const { repo } = await seedRepo();
  const portal = await startPortal(repo);
  const ownerCookie = browserCookie(OWNER, 'owner@example.com', 'Owner Example');
  try {
    // 1. Name-only update on auto bot.
    const before = repo.getByBotAppId(BOT_AUTO);
    const nameForm = new FormData();
    nameForm.set('displayName', 'Renamed Auto Bot');
    nameForm.set('revision', before.revision);
    nameForm.set('iconMode-edit', 'keep');
    const res1 = await postEdit(portal.baseUrl, BOT_AUTO, ownerCookie, nameForm);
    assert.equal(res1.status, 302);
    const loc1 = res1.headers.get('location');
    assert.match(loc1, /updated=1/);
    assert.match(decodeURIComponent(loc1), /v1\.2\.12/);
    assert.match(decodeURIComponent(loc1), /Download the updated Teams package/i);

    // Follow redirect to verify bot detail page shows Teams package update callout & Edit action.
    const detailHtml = await (await fetch(`${portal.baseUrl}${loc1}`, { headers: { cookie: ownerCookie } })).text();
    assert.match(detailHtml, /Edit name &amp; icons/);
    assert.match(detailHtml, /Teams package update required/);
    assert.match(detailHtml, /24\+ hours/);
    assert.match(detailHtml, /Teams Web.*desktop cache.*remove and re-add/i);
    assert.match(detailHtml, /Download updated Teams package/);

    const afterName = repo.getByBotAppId(BOT_AUTO);
    assert.equal(afterName.displayName, 'Renamed Auto Bot');
    assert.equal(afterName.presetSlug, 'high-voltage');
    assert.equal(afterName.botAppId, BOT_AUTO);
    assert.equal(afterName.manifestId, before.manifestId);
    assert.equal(afterName.uamiName, before.uamiName);
    assert.equal(afterName.azureBotName, before.azureBotName);
    assert.equal(afterName.manifestRevision, 1);
    assert.equal(portal.azureUpdates.length, 1);
    assert.equal(portal.pushedProfiles.length, 1);
    assert.equal(portal.pushedProfiles[0].profile.displayName, 'Renamed Auto Bot');

    // 2. No-op update must NOT bump manifestRevision or touch Azure.
    const noopForm = new FormData();
    noopForm.set('displayName', 'Renamed Auto Bot');
    noopForm.set('revision', afterName.revision);
    noopForm.set('iconMode-edit', 'keep');
    const resNoop = await postEdit(portal.baseUrl, BOT_AUTO, ownerCookie, noopForm);
    assert.equal(resNoop.status, 302);
    assert.match(decodeURIComponent(resNoop.headers.get('location')), /No changes to save/);
    assert.equal(repo.getByBotAppId(BOT_AUTO).manifestRevision, 1);
    assert.equal(portal.azureUpdates.length, 1);

    // 3. Icon-only (color upload) from a preset preserves outline and bumps manifestRevision -> 2.
    const customColor = await makeColorPng({ r: 220, g: 40, b: 90 });
    const iconOnlyForm = new FormData();
    iconOnlyForm.set('displayName', 'Renamed Auto Bot');
    iconOnlyForm.set('revision', afterName.revision);
    iconOnlyForm.set('iconMode-edit', 'upload');
    iconOnlyForm.set('iconColor', new Blob([customColor], { type: 'image/png' }), 'color.png');
    const res2 = await postEdit(portal.baseUrl, BOT_AUTO, ownerCookie, iconOnlyForm);
    assert.equal(res2.status, 302);
    const afterIcon = repo.getByBotAppId(BOT_AUTO);
    assert.equal(afterIcon.presetSlug, null);
    assert.ok(afterIcon.iconColor);
    assert.ok(afterIcon.iconOutline, 'preset outline should be preserved on color-only replacement');
    await validateTeamsIcon(afterIcon.iconColor, 'color');
    await validateTeamsIcon(afterIcon.iconOutline, 'outline');
    assert.equal(afterIcon.manifestRevision, 2);

    // 4. Combined update (name + both icons) bumps manifestRevision -> 3 and updates ZIP.
    const customColor2 = await makeColorPng({ r: 20, g: 180, b: 80 });
    const customOutline2 = await makeOutlinePng();
    const combinedForm = new FormData();
    combinedForm.set('displayName', 'Final Brand Bot');
    combinedForm.set('revision', afterIcon.revision);
    combinedForm.set('iconMode-edit', 'upload');
    combinedForm.set('iconColor', new Blob([customColor2], { type: 'image/png' }), 'color2.png');
    combinedForm.set('iconOutline', new Blob([customOutline2], { type: 'image/png' }), 'outline2.png');
    const res3 = await postEdit(portal.baseUrl, BOT_AUTO, ownerCookie, combinedForm);
    assert.equal(res3.status, 302);
    const afterCombined = repo.getByBotAppId(BOT_AUTO);
    assert.equal(afterCombined.displayName, 'Final Brand Bot');
    assert.equal(afterCombined.manifestRevision, 3);

    // Download generated Teams ZIP and confirm manifest version, name, icons, and twin-config.json match.
    const zipRes = await fetch(`${portal.baseUrl}/portal/bots/${BOT_AUTO}/teams-zip?confirmed=1`, {
      headers: { cookie: ownerCookie },
    });
    assert.equal(zipRes.status, 200);
    assert.match(zipRes.headers.get('content-disposition'), /v1\.2\.14/);
    const zip = await JSZip.loadAsync(Buffer.from(await zipRes.arrayBuffer()));
    const manifest = JSON.parse(await zip.file('manifest.json').async('string'));
    const twinConfig = JSON.parse(await zip.file('twin-config.json').async('string'));
    assert.equal(manifest.version, '1.2.14');
    assert.equal(manifest.id, before.manifestId);
    assert.equal(manifest.bots[0].botId, BOT_AUTO);
    assert.equal(manifest.name.short, 'Final Brand Bot');
    assert.equal(twinConfig.displayName, 'Final Brand Bot');
    assert.deepEqual(await zip.file('color.png').async('nodebuffer'), afterCombined.iconColor);
    assert.deepEqual(await zip.file('outline.png').async('nodebuffer'), afterCombined.iconOutline);

    // Verify manual bot edit NEVER touches Azure.
    const manualBot = repo.getByBotAppId(BOT_MANUAL);
    const azureCountBeforeManual = portal.azureUpdates.length;
    const manualForm = new FormData();
    manualForm.set('displayName', 'Manual Renamed');
    manualForm.set('revision', manualBot.revision);
    manualForm.set('iconMode-edit', 'keep');
    const resManual = await postEdit(portal.baseUrl, BOT_MANUAL, ownerCookie, manualForm);
    assert.equal(resManual.status, 302);
    assert.equal(portal.azureUpdates.length, azureCountBeforeManual);

    // 5. Outline-only upload preserves existing custom color icon and bumps manifestRevision.
    const beforeOutlineOnly = repo.getByBotAppId(BOT_AUTO);
    const prevColorBytes = Buffer.from(beforeOutlineOnly.iconColor);
    const freshOutline = await makeOutlinePng(8);
    const outlineOnlyForm = new FormData();
    outlineOnlyForm.set('displayName', beforeOutlineOnly.displayName);
    outlineOnlyForm.set('revision', beforeOutlineOnly.revision);
    outlineOnlyForm.set('iconMode-edit', 'upload');
    outlineOnlyForm.set('iconOutline', new Blob([freshOutline], { type: 'image/png' }), 'outline-only.png');
    const resOutlineOnly = await postEdit(portal.baseUrl, BOT_AUTO, ownerCookie, outlineOnlyForm);
    assert.equal(resOutlineOnly.status, 302);
    const afterOutlineOnly = repo.getByBotAppId(BOT_AUTO);
    assert.deepEqual(afterOutlineOnly.iconColor, prevColorBytes);
    assert.equal(afterOutlineOnly.manifestRevision, beforeOutlineOnly.manifestRevision + 1);

    // 6. Switching to a preset clears custom bytes and bumps manifestRevision; unknown preset rejected.
    const badPreset = new FormData();
    badPreset.set('displayName', afterOutlineOnly.displayName);
    badPreset.set('revision', afterOutlineOnly.revision);
    badPreset.set('iconMode-edit', 'preset');
    badPreset.set('presetSlug', 'does-not-exist-slug');
    const resBadPreset = await postEdit(portal.baseUrl, BOT_AUTO, ownerCookie, badPreset);
    assert.equal(resBadPreset.status, 400);

    const goodPreset = new FormData();
    goodPreset.set('displayName', afterOutlineOnly.displayName);
    goodPreset.set('revision', afterOutlineOnly.revision);
    goodPreset.set('iconMode-edit', 'preset');
    goodPreset.set('presetSlug', 'high-voltage');
    const resGoodPreset = await postEdit(portal.baseUrl, BOT_AUTO, ownerCookie, goodPreset);
    assert.equal(resGoodPreset.status, 302);
    const afterPreset = repo.getByBotAppId(BOT_AUTO);
    assert.equal(afterPreset.presetSlug, 'high-voltage');
    assert.equal(afterPreset.iconColor, null);
    assert.equal(afterPreset.iconOutline, null);
    assert.equal(afterPreset.manifestRevision, afterOutlineOnly.manifestRevision + 1);
  } finally {
    await portal.close();
  }
});

test('failure and rollback: Azure failure prevents registry write; registry failure rolls back Azure; stale revision rejected', async () => {
  const { backend, repo } = await seedRepo();
  const azureCalls = [];
  let failAzure = true;
  const portal = await startPortal(repo, {
    updateAzureBot: async (input) => {
      azureCalls.push(input);
      if (failAzure) throw new Error('ARM 503 ServiceUnavailable');
      return { previousDisplayName: 'Original Auto Bot', previousIconUrl: 'https://cdn.example/original.png' };
    },
  });
  const ownerCookie = browserCookie(OWNER, 'owner@example.com', 'Owner Example');
  try {
    // 1. Azure update failure -> 502, registry + manifestRevision untouched, no WS push.
    const before = repo.getByBotAppId(BOT_AUTO);
    const form1 = new FormData();
    form1.set('displayName', 'Should Not Save');
    form1.set('revision', before.revision);
    form1.set('iconMode-edit', 'keep');
    const resAzureFail = await postEdit(portal.baseUrl, BOT_AUTO, ownerCookie, form1);
    assert.equal(resAzureFail.status, 502);
    assert.match(await resAzureFail.text(), /No changes were saved/);
    assert.equal(repo.getByBotAppId(BOT_AUTO).displayName, 'Original Auto Bot');
    assert.equal(repo.getByBotAppId(BOT_AUTO).manifestRevision, 0);
    assert.equal(portal.pushedProfiles.length, 0);

    // 2. Azure succeeds, then registry write throws -> Azure is rolled back with previous displayName + iconUrlOverride.
    failAzure = false;
    azureCalls.length = 0;
    backend.failNextUpsert = new Error('Table storage timeout');
    const form2 = new FormData();
    form2.set('displayName', 'Registry Will Fail');
    form2.set('revision', before.revision);
    form2.set('iconMode-edit', 'keep');
    const resRegFail = await postEdit(portal.baseUrl, BOT_AUTO, ownerCookie, form2);
    assert.equal(resRegFail.status, 500);
    assert.match(await resRegFail.text(), /No changes were kept/);
    assert.equal(azureCalls.length, 2, 'expected forward Azure update plus rollback update');
    assert.equal(azureCalls[0].displayName, 'Registry Will Fail');
    assert.equal(azureCalls[1].displayName, 'Original Auto Bot');
    assert.equal(azureCalls[1].iconUrlOverride, 'https://cdn.example/original.png');
    assert.equal(repo.getByBotAppId(BOT_AUTO).displayName, 'Original Auto Bot');
    assert.equal(repo.getByBotAppId(BOT_AUTO).manifestRevision, 0);
    assert.equal(portal.pushedProfiles.length, 0);

    // 3. Stale revision rejected with 409 BEFORE touching Azure or registry, returning fresh revision in JSON.
    azureCalls.length = 0;
    const formStale = new FormData();
    formStale.set('displayName', 'Stale Edit');
    formStale.set('revision', 'etag-stale');
    formStale.set('iconMode-edit', 'keep');
    const resStale = await postEdit(portal.baseUrl, BOT_AUTO, ownerCookie, formStale, { accept: 'application/json' });
    assert.equal(resStale.status, 409);
    const staleJson = await resStale.json();
    assert.equal(staleJson.revision, before.revision);
    assert.equal(azureCalls.length, 0);
    assert.equal(repo.getByBotAppId(BOT_AUTO).displayName, 'Original Auto Bot');

    // 4. Backend 412 conflict AFTER Azure update reloads authoritative row and reconciles Azure to it (never clobbering with stale pre-flight name).
    azureCalls.length = 0;
    const backendIdx = backend.rows.findIndex((r) => r.botAppId === BOT_AUTO);
    backend.failNextUpsert = Object.assign(new Error('PreconditionFailed'), { statusCode: 412 });
    const originalUpdateAzure = portal.azureUpdates;
    void originalUpdateAzure;
    const portalConflict = await startPortal(repo, {
      updateAzureBot: async (input) => {
        azureCalls.push(input);
        if (azureCalls.length === 1) {
          // Simulate another worker committing a newer displayName in storage mid-flight.
          backend.rows[backendIdx] = {
            ...backend.rows[backendIdx],
            displayName: 'Committed By Other Worker',
            revision: 'etag-other-worker',
            manifestRevision: 5,
          };
        }
        return { previousDisplayName: 'Original Auto Bot', previousIconUrl: 'https://cdn.example/original.png' };
      },
    });
    try {
      const formConflict = new FormData();
      formConflict.set('displayName', 'Losing Edit');
      formConflict.set('revision', before.revision);
      formConflict.set('iconMode-edit', 'keep');
      const resConflict = await postEdit(portalConflict.baseUrl, BOT_AUTO, ownerCookie, formConflict, { accept: 'application/json' });
      assert.equal(resConflict.status, 409);
      const conflictJson = await resConflict.json();
      assert.equal(conflictJson.revision, 'etag-other-worker');
      assert.equal(azureCalls.length, 2);
      assert.equal(azureCalls[0].displayName, 'Losing Edit');
      assert.equal(azureCalls[1].displayName, 'Committed By Other Worker');
    } finally {
      await portalConflict.close();
    }
  } finally {
    await portal.close();
  }
});

test('GET /portal/bots/:id/appearance, JSON edit payload, and cached preset-icons static headers', async () => {
  const { repo } = await seedRepo();
  const portal = await startPortal(repo);
  const ownerCookie = browserCookie(OWNER, 'owner@example.com', 'Owner Example');
  const otherCookie = browserCookie(OTHER, 'other@example.com', 'Other User');
  try {
    const getRes = await fetch(`${portal.baseUrl}/portal/bots/${BOT_AUTO}/appearance`, {
      headers: { cookie: ownerCookie, accept: 'application/json' },
    });
    assert.equal(getRes.status, 200);
    const meta = await getRes.json();
    assert.equal(meta.botAppId, BOT_AUTO);
    assert.equal(meta.displayName, repo.getByBotAppId(BOT_AUTO).displayName);
    assert.equal(meta.revision, repo.getByBotAppId(BOT_AUTO).revision);
    assert.equal(meta.maxDisplayNameLength, BOT_DISPLAY_NAME_MAX_LENGTH);
    assert.ok(Array.isArray(meta.presets) && meta.presets.length > 0);

    const forbidden = await fetch(`${portal.baseUrl}/portal/bots/${BOT_AUTO}/appearance`, {
      headers: { cookie: otherCookie, accept: 'application/json' },
    });
    assert.equal(forbidden.status, 403);

    const pending = await fetch(`${portal.baseUrl}/portal/bots/${BOT_PENDING}/appearance`, {
      headers: { cookie: ownerCookie, accept: 'application/json' },
    });
    assert.equal(pending.status, 409);

    const editForm = new FormData();
    editForm.set('displayName', 'Renamed Via Console');
    editForm.set('revision', meta.revision);
    editForm.set('iconMode-edit', 'preset');
    editForm.set('presetSlug', 'robot');
    const editRes = await postEdit(portal.baseUrl, BOT_AUTO, ownerCookie, editForm, { accept: 'application/json' });
    assert.equal(editRes.status, 200);
    const saved = await editRes.json();
    assert.equal(saved.status, 'succeeded');
    assert.equal(saved.changed, true);
    assert.equal(saved.bot.displayName, 'Renamed Via Console');
    assert.equal(saved.bot.presetSlug, 'robot');
    assert.ok(saved.bot.revision && saved.bot.revision !== meta.revision);

    // Preset icon static route keeps explicit 1-day public caching instead of being stripped.
    const iconRes = await fetch(`${portal.baseUrl}/portal/preset-icons/robot/color-thumb.png`, {
      headers: { cookie: ownerCookie },
    });
    assert.equal(iconRes.status, 200);
    assert.equal(iconRes.headers.get('cache-control'), 'public, max-age=86400');
  } finally {
    await portal.close();
  }
});
