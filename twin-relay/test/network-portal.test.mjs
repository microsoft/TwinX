// Copyright (c) Microsoft Corporation.
// Licensed under the MIT License.

import assert from 'node:assert/strict';
import { createHmac } from 'node:crypto';
import test from 'node:test';
import { Script, runInNewContext } from 'node:vm';
import { setTimeout as delay } from 'node:timers/promises';
import express from 'express';

import { BotsRepo } from '../dist/registry/bots-repo.js';
import { buildPortalRouter } from '../dist/portal/routes.js';
import { buildAuth } from '../dist/portal/auth.js';
import { openSettings } from '../dist/registry/settings.js';
import { log } from '../dist/shared/log.js';
import { networkDiagnostics } from '../dist/shared/network-diagnostics.js';
import { peerReadScope } from '../dist/peer/read-scope.js';
import { csrfHeaders, generation, sessionStore } from './fixtures/portal-session.mjs';

const OWNER = '00000000-0000-4000-8000-000000000001';
const OTHER_OWNER = '00000000-0000-4000-8000-000000000009';
const SOURCE_BOT = '11111111-1111-4111-8111-111111111111';
const BETA_BOT = '22222222-2222-4222-8222-222222222222';
const OTHER_BOT = '33333333-3333-4333-8333-333333333333';
const PRIVATE_BOT = '44444444-4444-4444-8444-444444444444';
const SCOPE = '19:test-network@thread.v2';
const COOKIE_SECRET = 'network-portal-test-cookie-secret';

class MemoryBackend {
  rows = [];
  revisions = 0;
  describe() { return 'memory:test'; }
  async init() {}
  async loadBots() { return this.rows.map((row) => ({ ...row })); }
  async upsertBot(row) {
    const revision = `e${++this.revisions}`;
    const index = this.rows.findIndex((candidate) => candidate.botAppId === row.botAppId);
    if (index < 0) this.rows.push({ ...row, revision });
    else this.rows[index] = { ...row, revision };
    return revision;
  }
  async deleteBot(botAppId) {
    this.rows = this.rows.filter((row) => row.botAppId !== botAppId);
  }
  async loadSetting() { return []; }
  async saveSetting() {}
  async loadUsers() { return []; }
  async upsertUser() {}
  async loadNotes() { return []; }
  async upsertNote() {}
  async close() {}
}

function sourceBot() {
  return {
    ownerOid: OWNER,
    ownerUpn: 'owner@example.com',
    ownerDisplayName: 'Owner Example',
    botAppId: SOURCE_BOT,
    uamiName: '',
    uamiResourceId: '',
    azureBotName: '',
    displayName: 'Twin Peer Alpha',
    manifestId: '55555555-5555-4555-8555-555555555555',
    iconColor: null,
    iconOutline: null,
    presetSlug: null,
    status: 'active',
    provisioningMode: 'manual',
    createdAt: 1,
    updatedAt: 1,
  };
}

function cookie(oid = OWNER, upn) {
  const body = Buffer.from(JSON.stringify({
    oid,
    upn: upn ?? (oid === OWNER ? 'owner@example.com' : 'other@example.com'),
    name: oid === OWNER ? 'Owner Example' : 'Other User',
    exp: Date.now() + 60_000,
    authMode: 'browser',
    generation,
  })).toString('base64url');
  const mac = createHmac('sha256', COOKIE_SECRET).update('portal-session-v2:' + body).digest('base64url');
  return `twin_portal_session=${body}.${mac}`;
}

const rawFetch = globalThis.fetch;
function fetch(url, init = {}) {
  const method = String(init.method ?? 'GET').toUpperCase();
  const headers = { ...(init.headers ?? {}) };
  if (method !== 'GET' && method !== 'HEAD' && headers.cookie) {
    const u = new URL(String(url));
    if (!('origin' in headers)) headers.origin = u.origin;
    if (!('sec-fetch-site' in headers)) headers['sec-fetch-site'] = 'same-origin';
    if (!('x-twin-csrf' in headers)) Object.assign(headers, csrfHeaders(headers.cookie, COOKIE_SECRET));
  }
  return rawFetch(url, { ...init, headers });
}

function publishedCard(capabilities, interests, availability) {
  return {
    capabilities,
    interests,
    availability,
    version: 3,
    updatedAt: '2026-10-11T05:00:00.000Z',
    publishedAt: '2026-10-11T05:01:00.000Z',
  };
}

async function startPortal({
  current = true,
  multiStale = false,
  manyCurrentScopes = 0,
  mixedScopeBudget = false,
  unnamed = false,
  cardWriteFailure = '',
  cardReadFailure = false,
  cardReadDelayMs = 0,
  onCardRead,
  presenceForScope,
  legacyLocalCard = false,
  extraScopes = [],
  remoteOwned = false,
  receptionFailure = false,
  networkUsers = [OWNER],
  admins = [],
  eligibilitySync,
  enrollmentFailure = false,
  allowedCreators = ['*@example.com'],
  creatorSelfEnrollmentEnabled = true,
  enrollmentSettings = { peerSelfEnrollmentEnabled: creatorSelfEnrollmentEnabled },
} = {}) {
  const backend = new MemoryBackend();
  const repo = new BotsRepo(backend);
  await repo.init();
  await repo.create(sourceBot());
  if (legacyLocalCard) {
    backend.rows[0].capabilityCardJson = JSON.stringify({
      capabilities: ['Legacy local value'],
      interests: [],
      availability: 'available',
      published: false,
      version: 1,
      updatedAt: Date.parse('2026-10-01T00:00:00.000Z'),
    });
    await repo.reload();
  }
  if (multiStale) {
    await repo.create({
      ...sourceBot(),
      botAppId: BETA_BOT,
      displayName: 'Twin Peer Beta',
      manifestId: '66666666-6666-4666-8666-666666666666',
    });
  }
  let directoryReads = 0;
  let renameWrites = 0;
  const membershipEnvironments = [];
  const directoryEnvironments = [];
  const renameEnvironments = [];
  let cardWrites = 0;
  let reception = true;
  let scopeDisplayName = unnamed ? '' : 'Twin Peer Network Test Chat';
  let ownerCard = legacyLocalCard ? undefined : {
    capabilities: ['Private owner draft detail'],
    interests: ['Owner-only planning'],
    availability: 'available',
    published: false,
    version: 7,
    updatedAt: '2026-10-11T05:02:00.000Z',
  };
  const reverifiedBots = new Set();
  let savedNetworkUsers = [...networkUsers];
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
    admins,
    creatorBootstrap: [],
    settingsPath: '',
    offlineNotice: true,
    creatorSelfEnrollmentEnabled,
    peerEnabled: true,
  };
  const app = express();
  app.use('/portal', buildPortalRouter({
    authFactory: (c, hooks) => buildAuth(c, { ...hooks, sessionStore }),
    cfg,
    repo,
    settings: {
      get: () => ({ allowedCreators, dbAdmins: [], networkUsers: savedNetworkUsers }),
      setAllowedCreators: async (entries) => { allowedCreators = [...entries]; },
      addAllowedCreators: async (entries) => { allowedCreators = [...new Set([...allowedCreators, ...entries])]; },
      setNetworkUsers: async (entries) => { savedNetworkUsers = [...entries]; },
      addNetworkUser: async (upn) => {
        if (enrollmentFailure) throw new Error('Storage unavailable');
        savedNetworkUsers = [...new Set([...savedNetworkUsers, upn])];
      },
    },
    adminSettings: { reload: async () => ({ presenceNotificationsEnabled: true, ...enrollmentSettings }) },
    users: { upsertSignIn: async () => {}, listAll: () => [] },
    onRegistryChange() {},
    getConnectionInfo: () => ({ connected: false, connectedSince: null, ownerUpn: null }),
    kickBot: () => false,
    sendCommand: () => false,
    notes: { reload: async () => {}, recentPublished: () => [] },
    readPeerMemberships: async (_botAppId, serviceKey) => {
      membershipEnvironments.push(serviceKey);
      return mixedScopeBudget
      ? [
          ...Array.from({ length: 8 }, (_, index) => ({
            scopeId: `stale-scope-${index}`,
            displayName: `Stale scope ${index}`,
            kind: 'group-chat',
            reportedAt: '2026-10-10T05:00:00.000Z',
            current: false,
          })),
          ...Array.from({ length: 32 }, (_, index) => ({
            scopeId: `current-scope-${index}`,
            displayName: `Current scope ${index}`,
            kind: 'group-chat',
            reportedAt: '2026-10-11T05:00:00.000Z',
            current: true,
          })),
        ]
      : manyCurrentScopes > 0
        ? Array.from({ length: manyCurrentScopes }, (_, index) => ({
            scopeId: `${SCOPE}-${index}`,
            displayName: `Bounded scope ${index}`,
            kind: 'group-chat',
            reportedAt: '2026-10-11T05:00:00.000Z',
            current: true,
          }))
        : [{
            scopeId: SCOPE,
            displayName: scopeDisplayName,
            ...(scopeDisplayName
              ? scopeDisplayName !== 'Twin Peer Network Test Chat'
                ? { displayNameOverride: scopeDisplayName, observedDisplayName: 'Twin Peer Network Test Chat' }
                : { observedDisplayName: 'Twin Peer Network Test Chat' }
              : {}),
            kind: 'group-chat',
            teamsUrl: 'https://teams.microsoft.com/l/chat/test',
            reportedAt: '2026-10-11T05:00:00.000Z',
            current: multiStale ? false : current,
          }, ...extraScopes];
    },
    readPeerDirectory: async (botAppId, scopeId, serviceKey, includePresence) => {
      directoryReads += 1;
      directoryEnvironments.push(serviceKey);
      if (current && !multiStale && !mixedScopeBudget) {
        assert.equal(includePresence, true, 'visible directory explicitly requests presence');
      }
      if (multiStale) {
        reverifiedBots.add(botAppId);
        if (reverifiedBots.size < 2) return [];
        return [{
          botId: OTHER_BOT,
          displayName: 'Research Twin',
          capabilityCard: publishedCard(
            ['Cross-source verified inventory'],
            ['Scoped collaboration'],
            'available',
          ),
        }];
      }
      if (!current) throw new Error('fresh roster unavailable');
      return [
        {
          botId: BETA_BOT,
          displayName: 'Twin Peer Beta',
          sameOwner: remoteOwned,
          online: includePresence ? false : null,
          homePortalUrl: `https://other-relay.test/portal?tab=network&focus=${BETA_BOT}`,
          acceptPeerMessages: true,
          capabilityCard: publishedCard(
            ['Distinctive inventory analysis'],
            ['Supply planning'],
            'limited',
          ),
        },
        {
          botId: OTHER_BOT,
          displayName: '<Research & Synthesis Twin>',
          online: includePresence ? (presenceForScope ? presenceForScope(scopeId) : true) : null,
          capabilityCard: publishedCard(['Research synthesis'], ['Knowledge systems'], 'available'),
        },
        {
          botId: PRIVATE_BOT,
          displayName: 'Private Draft Twin',
          privateDraftSecret: 'Foreign private draft must not escape Peer authority',
        },
      ];
    },
    readPeerReception: async () => {
      if (receptionFailure) throw new Error('Peer reception unavailable');
      return reception;
    },
    writePeerReception: async (botAppId, enabled) => {
      assert.equal(botAppId, SOURCE_BOT);
      if (receptionFailure) throw new Error('Peer reception unavailable');
      reception = enabled;
      return reception;
    },
    syncPeerReceptionEligibility: eligibilitySync,
    readPeerCapabilityCard: async (botAppId) => {
      onCardRead?.();
      if (cardReadDelayMs) await delay(cardReadDelayMs);
      if (cardReadFailure) throw new Error('Peer read unavailable');
      return botAppId === SOURCE_BOT ? ownerCard : undefined;
    },
    writePeerCapabilityCard: async (botAppId, input) => {
      assert.equal(botAppId, SOURCE_BOT);
      cardWrites += 1;
      if (cardWriteFailure === 'conflict') throw new Error('HTTP 409 version conflict');
      if (cardWriteFailure === 'unavailable') throw new Error('Peer storage unavailable');
      if (input.expectedVersion !== ownerCard?.version) throw new Error('HTTP 409 version conflict');
      ownerCard = {
        capabilities: input.capabilities,
        interests: input.interests,
        availability: input.availability,
        published: input.published,
        version: (ownerCard?.version ?? 0) + 1,
        updatedAt: '2026-10-11T08:00:00.000Z',
        ...(input.published ? { publishedAt: '2026-10-11T08:00:00.000Z' } : {}),
      };
      return ownerCard;
    },
    writePeerScopeDisplayName: async (botAppId, scopeId, displayName, serviceKey) => {
      assert.equal(botAppId, SOURCE_BOT);
      assert.equal(scopeId, SCOPE);
      renameWrites += 1;
      renameEnvironments.push(serviceKey);
      scopeDisplayName = displayName;
      return {
        scopeId,
        displayName,
        updatedAt: '2026-10-11T06:00:00.000Z',
      };
    },
  }));
  const server = await new Promise((resolve) => {
    const listener = app.listen(0, '127.0.0.1', () => resolve(listener));
  });
  cfg.publicBaseUrl = `http://127.0.0.1:${server.address().port}`;
  return {
    server,
    base: cfg.publicBaseUrl,
    repo,
    get networkUsers() { return savedNetworkUsers; },
    get allowedCreators() { return allowedCreators; },
    get reception() { return reception; },
    get directoryReads() { return directoryReads; },
    get renameWrites() { return renameWrites; },
    get cardWrites() { return cardWrites; },
    get ownerCard() { return ownerCard; },
    membershipEnvironments,
    directoryEnvironments,
    renameEnvironments,
  };
}

async function close(fixture) {
  await new Promise((resolve) => fixture.server.close(resolve));
}

test('online enrollment switches are independent and close stale confirmation forms', async () => {
  const live = { creatorSelfEnrollmentEnabled: false, peerSelfEnrollmentEnabled: true };
  const fixture = await startPortal({ allowedCreators: [], networkUsers: [], enrollmentSettings: live });
  try {
    const get = path => fetch(`${fixture.base}/portal${path}`, { redirect: 'manual', headers: { cookie: cookie() } });
    const post = (path, body) => fetch(`${fixture.base}/portal${path}`, {
      method: 'POST', redirect: 'manual',
      headers: { cookie: cookie(), origin: fixture.base }, body: new URLSearchParams(body),
    });
    assert.equal((await get('/creators/join')).status, 404);
    assert.equal((await get('?tab=network')).headers.get('location'), '/portal/peer/join');
    live.creatorSelfEnrollmentEnabled = true;
    assert.match(await (await get('/register')).text(), /cf-tpl-creator/);
    live.creatorSelfEnrollmentEnabled = false;
    assert.equal((await post('/creators/join', { consent: 'yes' })).status, 404);
    assert.deepEqual(fixture.allowedCreators, []);
    live.creatorSelfEnrollmentEnabled = true;
    live.peerSelfEnrollmentEnabled = false;
    assert.equal((await post('/creators/join', { consent: 'yes' })).status, 303);
    assert.equal((await post('/peer/join', { consent: 'yes' })).status, 403);
    assert.deepEqual(fixture.networkUsers, []);
    live.peerSelfEnrollmentEnabled = true;
    assert.equal((await post('/peer/join', { consent: 'yes' })).status, 200);
    assert.deepEqual(fixture.networkUsers, ['owner@example.com']);
    live.peerSelfEnrollmentEnabled = false;
    assert.equal((await get('?tab=network')).status, 200);
  } finally { await close(fixture); }
});

test('self-enrollment requires sign-in, same-origin consent, and only adds the session account', async () => {
  const fixture = await startPortal({ networkUsers: [OTHER_OWNER], eligibilitySync: async () => ({ enabled: 1, failed: 0 }) });
  try {
    const page = await fetch(`${fixture.base}/portal/peer/join`, { headers: { cookie: cookie() } });
    const html = await page.text();
    assert.match(html, /existing and future bots/);
    assert.match(html, /AI credits/);
    assert.match(html, /Accept Peer messages/);
    assert.match(html, /href="\/portal\?tab=network" aria-current="page">[\s\S]*?Network<\/a>/);
    assert.match(html, /href="\/portal\?tab=bots">[\s\S]*?Bots<\/a>/);
    assert.match(html, /<div id="portal-menu" popover>[\s\S]*?href="\/">Home<\/a>/);
    assert.match(html, /Stop receiving:/);
    assert.match(html, /Stop sending:/);
    assert.doesNotMatch(html, /disable Peer on that bot entirely/);
    assert.doesNotMatch(html, /class="nav-new"/);
    const article = html.match(/<article class="card">([\s\S]*?)<\/article>/)[1];
    assert.doesNotMatch(article, /\bRelay\b|\bProduction\b|\bTest\b/);
    assert.match(article, /<a href="\/portal\?tab=network">Network<\/a>/);
    assert.ok(article.replace(/<[^>]+>/g, ' ').trim().split(/\s+/).length < 260);
    const home = await (await fetch(`${fixture.base}/portal?tab=bots`, { headers: { cookie: cookie() } })).text();
    assert.doesNotMatch(home, /href="\/portal\/peer\/join"/);
    assert.deepEqual(fixture.networkUsers, [OTHER_OWNER]);
    const post = (headers, body) => fetch(`${fixture.base}/portal/peer/join`, {
      method: 'POST', redirect: 'manual',
      headers: { cookie: cookie(), origin: fixture.base, 'content-type': 'application/x-www-form-urlencoded', ...headers },
      body,
    });

    test('switch off restores admin-managed Creator and eligibility-only Network navigation', async () => {
      const fixture = await startPortal({ allowedCreators: [], networkUsers: [OTHER_OWNER], creatorSelfEnrollmentEnabled: false });
      try {
        const get = (path, who = OWNER) => fetch(`${fixture.base}/portal${path}`, { redirect: 'manual', headers: { cookie: cookie(who) } });
        const home = await (await get('')).text();
        assert.match(await (await get('', OTHER_OWNER)).text(), /Ask an admin to add you/);
        assert.doesNotMatch(home, /href="\/portal(?:\/creators\/join|\?tab=network)"/);
        assert.match(await (await get('', OTHER_OWNER)).text(), /href="\/portal\?tab=network"/);
        assert.equal((await get('?tab=network')).status, 403);
        assert.equal((await get('/creators/join')).status, 404);
        const post = await fetch(`${fixture.base}/portal/creators/join`, {
          method: 'POST', headers: { cookie: cookie(), origin: fixture.base }, body: new URLSearchParams({ confirm: 'yes' }),
        });
        assert.equal(post.status, 404);
        assert.deepEqual(fixture.allowedCreators, []);
        assert.deepEqual(fixture.networkUsers, [OTHER_OWNER]);
      } finally { await close(fixture); }
    });

    test('a signed-in viewer can confirm Creator access for themselves without enrolling in Network', async () => {
      const fixture = await startPortal({ allowedCreators: [OTHER_OWNER], networkUsers: [] });
      try {
        const url = `${fixture.base}/portal/creators/join`;
        const page = await fetch(`${fixture.base}/portal/peer/join`, { headers: { cookie: cookie() } });
        const html = await page.text();
        assert.match(html, /data-cf="cf-tpl-creator"/);
        assert.match(html, /data-cf-title="Become a creator\?"/);
        const post = (body, origin = fixture.base, session = cookie()) => fetch(url, {
          method: 'POST', redirect: 'manual', headers: { cookie: session, origin }, body: new URLSearchParams(body),
        });
        assert.equal((await post({ consent: 'yes' }, fixture.base, '')).status, 401);
        assert.equal((await post({ consent: 'yes' }, 'https://other.example')).status, 403);
        assert.equal((await post({})).status, 400);
        assert.equal((await post({ consent: 'yes' }, fixture.base, cookie(OWNER, 'unknown'))).status, 400);
        assert.equal((await post({ consent: 'yes' }, fixture.base, cookie(OWNER, '*@example.com'))).status, 400);
        assert.deepEqual(fixture.allowedCreators, [OTHER_OWNER]);
        const register = () => fetch(`${fixture.base}/portal/register`, { headers: { cookie: cookie() } });
        const before = await (await register()).text();
        assert.match(before, /data-cf="cf-tpl-creator"/);
        assert.doesNotMatch(before, /id="autoForm"/);
        const saved = await post({ consent: 'yes', oid: 'untrusted', upn: 'attacker@example.com', from: 'register' });
        assert.equal(saved.status, 303);
        assert.equal(saved.headers.get('location'), '/portal/register');
        assert.match(await (await register()).text(), /id="autoForm"/);
        assert.equal((await post({ consent: 'yes' })).headers.get('location'), '/portal');
        assert.equal((await post({ consent: 'yes', from: 'network' })).headers.get('location'), '/portal/peer/join');
        assert.deepEqual(fixture.allowedCreators, [OTHER_OWNER, 'owner@example.com']);
        assert.deepEqual(fixture.networkUsers, []);
      } finally { await close(fixture); }
    });
    assert.equal((await post({ cookie: '' }, 'consent=yes')).status, 401);
    assert.equal((await post({ origin: 'https://evil.example' }, 'consent=yes')).status, 403);
    assert.equal((await post({}, '')).status, 400);
    assert.equal((await post({}, 'consent=yes&oid=attacker&upn=attacker@example.com&networkUsers=*@example.com')).status, 303);
    assert.equal((await post({}, 'consent=yes')).status, 303);
    assert.deepEqual(fixture.networkUsers, [OTHER_OWNER, 'owner@example.com']);
    const joinedHome = await (await fetch(`${fixture.base}/portal?tab=bots`, { headers: { cookie: cookie() } })).text();
    assert.doesNotMatch(joinedHome, /href="\/portal\/peer\/join"/);
    assert.match(joinedHome, /href="\/portal\?tab=network"/);
    const network = await (await fetch(`${fixture.base}/portal?tab=network`, { headers: { cookie: cookie() } })).text();
    assert.match(network, /<div id="portal-menu" popover>[\s\S]*?href="\/">Home<\/a>/);
    assert.doesNotMatch(network, /my bots/i);
    assert.match(await (await fetch(`${fixture.base}/portal/peer/join`, { headers: { cookie: cookie() } })).text(), /Your account has joined/);
  } finally { await close(fixture); }
});

test('self-enrollment keeps the guide readable but checks current Creator access before writing', async () => {
  const allowedCreators = [OWNER];
  let syncs = 0;
  const fixture = await startPortal({ networkUsers: [], allowedCreators, eligibilitySync: async () => {
    syncs++;
    return { enabled: 0, failed: 0 };
  } });
  try {
    const getPage = async () => (await fetch(`${fixture.base}/portal/peer/join`, { headers: { cookie: cookie() } })).text();
    assert.match(await getPage(), /name="consent"/);
    allowedCreators.splice(0);
    const html = await getPage();
    assert.match(html, /Become a creator before joining the network/);
    assert.doesNotMatch(html, /action="\/portal\/peer\/join"/);
    const response = await fetch(`${fixture.base}/portal/peer/join`, {
      method: 'POST', headers: { cookie: cookie(), origin: fixture.base, 'content-type': 'application/x-www-form-urlencoded' },
      body: 'consent=yes',
    });
    assert.equal(response.status, 403);
    assert.deepEqual(fixture.networkUsers, []);
    assert.equal(syncs, 0);
  } finally { await close(fixture); }
});

test('admin allowlist forms save independently, including explicit empty lists', async () => {
  let syncs = 0;
  const fixture = await startPortal({ admins: [OWNER], networkUsers: [OWNER], eligibilitySync: async () => {
    syncs++;
    return { enabled: 0, failed: 0 };
  } });
  try {
    const html = await (await fetch(`${fixture.base}/portal/admin/creators`, { headers: { cookie: cookie() } })).text();
    const forms = [...html.matchAll(/<form\b[^>]*>[\s\S]*?<\/form>/g)].map(m => m[0]);
    const creatorForm = forms.find(f => f.includes('name="allowedCreators"'));
    const networkForm = forms.find(f => f.includes('name="networkUsers"'));
    assert.match(creatorForm, /Save Creator allowlist/);
    assert.doesNotMatch(creatorForm, /name="networkUsers"/);
    assert.match(networkForm, /Save Network allowlist/);
    assert.doesNotMatch(networkForm, /name="allowedCreators"/);
    const post = (body, oid = OWNER) => fetch(`${fixture.base}/portal/admin/creators`, {
      method: 'POST', redirect: 'manual',
      headers: { cookie: cookie(oid), 'content-type': 'application/x-www-form-urlencoded' },
      body,
    });
    assert.equal((await post('allowedCreators=new%40example.com')).status, 302);
    assert.deepEqual(fixture.allowedCreators, ['new@example.com']);
    assert.deepEqual(fixture.networkUsers, [OWNER]);
    assert.equal(syncs, 0);
    assert.equal((await post('networkUsers=')).status, 302);
    assert.deepEqual(fixture.networkUsers, []);
    assert.deepEqual(fixture.allowedCreators, ['new@example.com']);
    assert.equal(syncs, 1);
    assert.equal((await post(`networkUsers=${OTHER_OWNER}`)).status, 302);
    assert.equal((await post('allowedCreators=')).status, 302);
    assert.deepEqual(fixture.allowedCreators, []);
    assert.deepEqual(fixture.networkUsers, [OTHER_OWNER]);
    assert.equal((await post('')).status, 400);
    assert.equal((await post('networkUsers=a&networkUsers=b')).status, 400);
    assert.equal((await post('networkUsers=', OTHER_OWNER)).status, 403);
    assert.deepEqual(fixture.networkUsers, [OTHER_OWNER]);
    assert.equal(syncs, 2);
  } finally { await close(fixture); }
});

test('self-enrollment reports persistence and reception failures separately', async () => {
  for (const enrollmentFailure of [false, true]) {
    const fixture = await startPortal({ networkUsers: [], enrollmentFailure, eligibilitySync: async () => ({ enabled: 0, failed: 1 }) });
    try {
      const response = await fetch(`${fixture.base}/portal/peer/join`, {
        method: 'POST', headers: { cookie: cookie(), origin: fixture.base, 'content-type': 'application/x-www-form-urlencoded' },
        body: 'consent=yes',
      });
      assert.equal(response.status, enrollmentFailure ? 503 : 200);
      assert.match(await response.text(), enrollmentFailure ? /Enrollment could not be saved/ : /enrollment is saved, but/);
      assert.deepEqual(fixture.networkUsers, enrollmentFailure ? [] : ['owner@example.com']);
    } finally { await close(fixture); }
  }
});

test('Network enrollment serializes concurrent additions and preserves settings after write failure', async () => {
  const backend = new MemoryBackend();
  let entries = ['existing@example.com'];
  let fail = false;
  backend.loadSetting = async (key) => key === 'network_users' ? [...entries] : [];
  backend.saveSetting = async (key, value) => {
    assert.equal(key, 'network_users');
    await new Promise(resolve => setTimeout(resolve, 5));
    if (fail) throw new Error('write failed');
    entries = [...value];
  };
  const settings = await openSettings(backend, []);
  await assert.rejects(settings.addNetworkUser(OWNER), /UPN/);
  await assert.rejects(settings.addNetworkUser('*@example.com'), /UPN/);
  await Promise.all([settings.addNetworkUser('Owner@Example.com'), settings.addNetworkUser('other@example.com'), settings.addNetworkUser('owner@example.com')]);
  assert.deepEqual(entries, ['existing@example.com', 'owner@example.com', 'other@example.com']);
  fail = true;
  await assert.rejects(settings.setNetworkUsers([]), /write failed/);
  assert.deepEqual(settings.get().networkUsers, entries);
  fail = false;
  await settings.addNetworkUser('owner@example.com');
  assert.deepEqual(settings.get().networkUsers, entries);
});

test('Network allowlist admits ordinary users and gives admins no bypass', async () => {
  const eligible = await startPortal({ networkUsers: [OTHER_OWNER] });
  const ineligibleAdmin = await startPortal({ networkUsers: [], admins: [OWNER] });
  try {
    const ordinary = await fetch(`${eligible.base}/portal?tab=network`, {
      headers: { cookie: cookie(OTHER_OWNER) },
    });

    test('saving a future Network allowlist addition triggers existing-bot reception sync', async () => {
      let syncs = 0;
      const fixture = await startPortal({
        networkUsers: [],
        admins: [OWNER],
        eligibilitySync: async () => {
          syncs += 1;
          return { enabled: 1, failed: 0 };
        },
      });
      try {
        const response = await fetch(`${fixture.base}/portal/admin/creators`, {
          method: 'POST',
          redirect: 'manual',
          headers: {
            cookie: cookie(),
            'content-type': 'application/x-www-form-urlencoded',
          },
          body: new URLSearchParams({
            allowedCreators: '*@example.com',
            networkUsers: OWNER,
          }),
        });
        assert.equal(response.status, 302);
        assert.equal(syncs, 1);
        assert.match(response.headers.get('location'), /Peer%20reception%20enabled/);
      } finally {
        await close(fixture);
      }
    });
    assert.equal(ordinary.status, 200);
    const admin = await fetch(`${ineligibleAdmin.base}/portal?tab=network`, {
      redirect: 'manual',
      headers: { cookie: cookie(OWNER) },
    });
    assert.equal(admin.status, 302);
    assert.equal(admin.headers.get('location'), '/portal/peer/join');
  } finally {
    await close(eligible);
    await close(ineligibleAdmin);
  }
});

test('Network excludes personal scopes before directory reads and recognizes remote owned bots', async () => {
  const fixture = await startPortal({ remoteOwned: true, extraScopes: [
    { scopeId: 'a:personal', kind: 'unknown', displayName: 'Personal chat', current: true },
    { scopeId: 'a:stale-personal', kind: 'unknown', displayName: 'Personal chat', current: false },
    { scopeId: '19:channel@thread.tacv2', kind: 'channel', displayName: 'Test channel', current: true },
  ] });
  try {
    const html = await (await fetch(`${fixture.base}/portal?tab=network`, { headers: { cookie: cookie() } })).text();
    const data = JSON.parse(html.match(/<script id="network-data" type="application\/json">(.*?)<\/script>/s)[1]);
    assert.equal(fixture.directoryReads, 2);
    assert.deepEqual(data.scopes.map(s => s.kind), ['group-chat', 'channel']);
    assert.ok(data.bots.every(b => b.scopeIds.every(id => !id.startsWith('a:'))));
    const remote = data.bots.find(b => b.botId === BETA_BOT);
    assert.equal(remote.owned, true);
    assert.equal(remote.managedHere, false);
    assert.equal(remote.connection, 'offline');
    assert.equal(data.bots.find(b => b.botId === OTHER_BOT).connection, 'online');
    assert.equal(data.bots.find(b => b.botId === PRIVATE_BOT).connection, 'unknown');
    assert.equal(remote.cardEditable, undefined);
    assert.match(remote.homePortalUrl, /^https:\/\/other-relay.test\/portal\?/);
    assert.equal(data.bots.find(b => b.botId === OTHER_BOT).owned, false);
    assert.doesNotMatch(html, /Personal chat/);
    assert.match(html, /scope.kind==='channel'\?'#':'💬'/);
    assert.match(html, /Change settings in home Portal/);
  } finally { await close(fixture); }
});

test('owned Network card reception defaults on, saves independently and rejects nonowners', async () => {
  const fixture = await startPortal();
  const post = (id, enabled, oid = OWNER) => fetch(`${fixture.base}/portal/network/bots/${id}/reception`, {
    method: 'POST', headers: { cookie: cookie(oid), 'content-type': 'application/json' },
    body: JSON.stringify({ enabled }),
  });
  try {
    assert.equal(fixture.reception, true);
    assert.equal((await post(SOURCE_BOT, false, OTHER_OWNER)).status, 403);
    assert.equal((await post(BETA_BOT, false)).status, 403);
    assert.equal((await post(SOURCE_BOT, 'false')).status, 400);
    assert.equal(fixture.reception, true);
    assert.deepEqual(await (await post(SOURCE_BOT, false)).json(), { enabled: false });
    assert.equal(fixture.repo.getByBotAppId(SOURCE_BOT).peerReceptionEnabled, false);
    assert.equal(fixture.repo.getByBotAppId(SOURCE_BOT).peerReceptionEligibilityApplied, true);
    const html = await (await fetch(`${fixture.base}/portal?tab=network`, { headers: { cookie: cookie() } })).text();
    const data = JSON.parse(html.match(/<script id="network-data" type="application\/json">(.*?)<\/script>/s)[1]);
    assert.equal(data.bots.find(b => b.botId === SOURCE_BOT).acceptPeerMessages, false);
    assert.match(html, /role="switch" data-peer-reception/);
    assert.deepEqual(await (await post(SOURCE_BOT, true)).json(), { enabled: true });
    assert.equal(fixture.cardWrites, 0);
  } finally { await close(fixture); }
});

test('failed reception reads and saves are not presented as enabled or saved', async () => {
  const fixture = await startPortal({ receptionFailure: true });
  try {
    const html = await (await fetch(`${fixture.base}/portal?tab=network`, { headers: { cookie: cookie() } })).text();
    const data = JSON.parse(html.match(/<script id="network-data" type="application\/json">(.*?)<\/script>/s)[1]);
    assert.equal(data.bots.find(b => b.botId === SOURCE_BOT).acceptPeerMessages, undefined);
    assert.match(html, /Peer reception setting.*could not be loaded/);
    const response = await fetch(`${fixture.base}/portal/network/bots/${SOURCE_BOT}/reception`, {
      method: 'POST', headers: { cookie: cookie(), 'content-type': 'application/json' }, body: '{"enabled":false}',
    });
    assert.equal(response.status, 503);
    assert.equal(fixture.reception, true);
  } finally { await close(fixture); }
});

test('authorized viewer renames one exact Portal scope and unsafe names stay escaped', async () => {
  const fixture = await startPortal();
  try {
    const saved = await fetch(`${fixture.base}/portal/network/scopes/display-name`, {
      method: 'POST',
      redirect: 'manual',
      headers: {
        cookie: cookie(),
        'content-type': 'application/x-www-form-urlencoded',
      },
      body: new URLSearchParams({
        botAppId: SOURCE_BOT,
        scopeId: SCOPE,
        displayName: '<script>shared & safe</script>',
        q: 'inventory',
        availability: 'limited',
        view: 'directory',
      }),
    });

    assert.equal(saved.status, 303);
    assert.match(saved.headers.get('location'), /tab=network/);
    assert.match(saved.headers.get('location'), /view=directory/);
    assert.match(saved.headers.get('location'), /q=inventory/);
    assert.equal(fixture.renameWrites, 1);

    const network = await fetch(`${fixture.base}${saved.headers.get('location')}`, {
      headers: { cookie: cookie() },
    });
    const html = await network.text();
    assert.equal(network.status, 200);
    assert.match(html, /Portal display name saved/);
    assert.doesNotMatch(html, /<script>shared & safe<\/script>/);
    assert.match(html, /\\u003cscript\\u003eshared/);
    assert.match(html, /Observed Teams name/);
  } finally {
    await close(fixture);
  }
});

test('explicit TEST management keeps memberships, directory, and scope rename on TEST', async () => {
  const fixture = await startPortal();
  try {
    const page = await fetch(`${fixture.base}/portal?tab=network&environment=test`, {
      headers: { cookie: cookie() },
    });
    assert.equal(page.status, 200);
    assert.ok(fixture.membershipEnvironments.length > 0);
    assert.ok(fixture.directoryEnvironments.length > 0);
    assert.ok(fixture.membershipEnvironments.every((key) => key === 'test'));
    assert.ok(fixture.directoryEnvironments.every((key) => key === 'test'));

    const saved = await fetch(`${fixture.base}/portal/network/scopes/display-name`, {
      method: 'POST',
      headers: {
        cookie: cookie(),
        'content-type': 'application/x-www-form-urlencoded',
      },
      body: new URLSearchParams({
        botAppId: SOURCE_BOT,
        scopeId: SCOPE,
        displayName: 'TEST scope',
        environment: 'test',
      }),
      redirect: 'manual',
    });
    assert.equal(saved.status, 303);
    assert.equal(fixture.membershipEnvironments.at(-1), 'test');
    assert.deepEqual(fixture.renameEnvironments, ['test']);
  } finally {
    await close(fixture);
  }
});

test('scope rename remains scope-viewer only and rejects guessed or invalid names', async () => {
  const fixture = await startPortal();
  const post = (oid, scopeId, displayName) => fetch(
    `${fixture.base}/portal/network/scopes/display-name`,
    {
      method: 'POST',
      redirect: 'manual',
      headers: {
        cookie: cookie(oid),
        'content-type': 'application/x-www-form-urlencoded',
      },
      body: new URLSearchParams({ botAppId: SOURCE_BOT, scopeId, displayName }),
    },
  );
  try {
    assert.equal((await post(OTHER_OWNER, SCOPE, 'Denied')).status, 403);
    assert.equal((await post(OWNER, '19:guessed@thread.v2', 'Denied')).status, 403);
    assert.equal((await post(OWNER, SCOPE, ' '.repeat(3))).status, 400);
    assert.equal((await post(OWNER, SCOPE, 'x'.repeat(81))).status, 400);
    assert.equal(fixture.renameWrites, 0);
  } finally {
    await close(fixture);
  }
});

test('an unnamed scope keeps the rename input empty instead of saving fallback copy', async () => {
  const fixture = await startPortal({ unnamed: true });
  try {
    const response = await fetch(`${fixture.base}/portal?tab=network&scope=${encodeURIComponent(SCOPE)}`, {
      headers: { cookie: cookie() },
    });
    const html = await response.text();
    assert.equal(response.status, 200);
    assert.doesNotMatch(html, /name="displayName"[^>]*value="Name unavailable"/);
  } finally {
    await close(fixture);
  }
});

test('Network renders Topology and Directory from one authorized projection', async () => {
  const fixture = await startPortal();
  try {
    const home = await fetch(`${fixture.base}/portal`, { headers: { cookie: cookie() } });
    const homeHtml = await home.text();
    assert.equal(home.status, 200);
    assert.match(homeHtml, /aria-label="Portal home"/);
    assert.match(homeHtml, /href="\/portal\?tab=bots"/);
    assert.match(homeHtml, /href="\/portal\?tab=network"/);
    assert.match(homeHtml, /Register another bot/);

    const network = await fetch(
      `${fixture.base}/portal?tab=network&view=directory&scope=${encodeURIComponent(SCOPE)}&q=inventory&availability=limited&focus=${BETA_BOT}`,
      { headers: { cookie: cookie() } },
    );
    const html = await network.text();
    assert.equal(network.status, 200);
    assert.match(network.headers.get('cache-control'), /no-store/);
    assert.equal((html.match(/data-view="/g) ?? []).length, 2);
    assert.match(html, /data-view="topology"[^>]*>Topology/);
    assert.match(html, /data-view="directory"[^>]*>Directory/);
    assert.doesNotMatch(html, /data-view="list"|>List</);
    assert.match(html, /id="network-directory"/);
    assert.match(html, /class="network-bot-card/);
    assert.match(html, /Distinctive inventory analysis/);
    assert.match(html, /Private owner draft detail/);
    assert.match(html, /"published":false/);
    assert.match(html, /data-card-editor/);
    assert.match(html, /Save private draft/);
    assert.match(html, /\/portal\/network\/bots\/.*\/capability-card/);
    assert.match(html, /Peer bot · read only/);
    assert.doesNotMatch(html, /Foreign private draft must not escape Peer authority/);
    assert.doesNotMatch(html, /Other Owner|Manage bot/);
    assert.doesNotMatch(html, /<Research & Synthesis Twin>/);
    assert.match(html, /\\u003cResearch \\u0026 Synthesis Twin\\u003e/);
    assert.match(html, /Open in Teams/);
    assert.match(html, /Browse bot cards in Directory/);
    assert.match(html, /beforeunload/);
    assert.match(html, /Discard unsaved.*label.*changes/);
    assert.match(html, /Inputs were kept/);
    assert.match(html, /bot\.capabilityCard=payload\.capabilityCard/);
    assert.match(html, /No matching bots in this authorized directory/);
    const clientScript = html.match(/<script>\s*(\(function\(\)\{[\s\S]*?\}\)\(\);)\s*<\/script>/);
    assert.ok(clientScript, 'Network client script is rendered');
    assert.doesNotThrow(() => new Script(clientScript[1]));
    assert.equal(fixture.directoryReads, 1);
  } finally {
    await close(fixture);
  }
});

test('Network shows actual connection independently of ownership and declared availability in every view', async () => {
  const fixture = await startPortal();
  try {
    const html = await (await fetch(`${fixture.base}/portal?tab=network`, { headers: { cookie: cookie() } })).text();
    const data = JSON.parse(html.match(/<script id="network-data" type="application\/json">(.*?)<\/script>/s)[1]);
    const script = html.match(/<script>\s*(\(function\(\)\{[\s\S]*?\}\)\(\);)\s*<\/script>/)[1];
    for (const botId of [SOURCE_BOT, OTHER_BOT]) {
      for (const [connection, label] of [['online', 'Online'], ['offline', 'Offline'], ['unknown', 'Status unknown']]) {
        const bot = data.bots.find(item => item.botId === botId);
        bot.connection = connection;
        bot.capabilityCard.availability = 'unavailable';
        data.focusBotId = botId;
        const element = () => ({
          innerHTML: '', value: '', hidden: false,
          setAttribute() {}, append() {}, querySelectorAll() { return []; },
          querySelector(selector) { return selector === '[data-card-editor]' ? null : element(); },
        });
        const elements = new Map();
        const document = {
          getElementById(id) {
            if (!elements.has(id)) elements.set(id, element());
            return elements.get(id);
          },
          querySelectorAll() { return []; },
          createElement: element,
        };
        document.getElementById('network-data').textContent = JSON.stringify(data);
        runInNewContext(script, { document, matchMedia: () => ({ matches: false }), window: { addEventListener() {} } });
        const directory = elements.get('network-directory').innerHTML;
        const card = directory.split('<button type="button" class="network-bot-card').find(item => item.includes(`data-id="${botId}"`));
        assert.match(card, new RegExp(`class="network-presence ${connection}"[^>]*>${label}</span>`));
        assert.match(card, /Declared unavailable/);
        assert.match(elements.get('network-graph').innerHTML, new RegExp(`class="network-graph-presence ${connection}"`));
        assert.ok(elements.get('network-graph').innerHTML.includes(`aria-label="${bot.displayName.replaceAll('&', '&amp;').replaceAll('<', '&lt;').replaceAll('>', '&gt;')} · ${label}"`));
        const detail = elements.get('network-detail').innerHTML;
        assert.match(detail, new RegExp(`</h2><small>[^<]*</small></div></div><span class="network-presence ${connection}"[^>]*>${label}</span>`));
        assert.match(detail, /Declared unavailable/);
        assert.doesNotMatch(detail, /Online status unknown/);
      }
    }
  } finally {
    await close(fixture);
  }
});

test('Network preserves a known Peer snapshot when a later exact scope returns unknown', async () => {
  for (const known of [true, false, null]) {
    const fixture = await startPortal({
      presenceForScope: scopeId => scopeId === SCOPE ? known : null,
      extraScopes: [{
        botId: SOURCE_BOT, scopeId: '19:later-presence@thread.v2', displayName: 'Later chat',
        kind: 'group-chat', current: true, reportedAt: '2026-10-11T05:00:00.000Z',
      }],
    });
    try {
      const html = await (await fetch(`${fixture.base}/portal?tab=network`, { headers: { cookie: cookie() } })).text();
      const data = JSON.parse(html.match(/<script id="network-data" type="application\/json">(.*?)<\/script>/s)[1]);
      assert.equal(data.bots.find(bot => bot.botId === OTHER_BOT).connection, known === true ? 'online' : known === false ? 'offline' : 'unknown');
      assert.equal(fixture.directoryReads, 2);
    } finally {
      await close(fixture);
    }
  }
});

test('Topology seeds separated bot and chat bounds even for dense networks', async () => {
  const fixture = await startPortal();
  try {
    const html = await (await fetch(`${fixture.base}/portal?tab=network`, { headers: { cookie: cookie() } })).text();
    const data = JSON.parse(html.match(/<script id="network-data" type="application\/json">(.*?)<\/script>/s)[1]);
    const script = html.match(/<script>\s*(\(function\(\)\{[\s\S]*?\}\)\(\);)\s*<\/script>/)[1];
    data.scopes = data.scopes.slice(0, 3);
    for (const count of [1, 34, 80]) {
      data.bots = Array.from({ length: count }, (_, index) => ({
        botId: `layout-${index}`, displayName: `Long fictional layout bot ${index}`,
        owned: index < 13, managedHere: false, connection: ['online', 'offline', 'unknown'][index % 3],
        scopeIds: [data.scopes[index % data.scopes.length].scopeId],
      }));
      const element = () => ({
        innerHTML: '', value: '', hidden: false, setAttribute() {}, append() {}, replaceChildren() {},
        querySelectorAll() { return []; }, querySelector() { return element(); },
      });
      const elements = new Map();
      const document = {
        getElementById(id) {
          if (!elements.has(id)) elements.set(id, element());
          return elements.get(id);
        },
        querySelectorAll() { return []; }, createElement: element,
      };
      document.getElementById('network-data').textContent = JSON.stringify(data);
      runInNewContext(script, { document, matchMedia: () => ({ matches: false }), window: { addEventListener() {} } });
      const pattern = /<g class="network-node (?:bot[^"]*|chat[^"]*)"[^>]*data-id="([^"]+)"[^>]*transform="translate\(([-\d.]+),([-\d.]+)\)"><rect x="([-\d.]+)" y="([-\d.]+)" width="([\d.]+)" height="([\d.]+)"/g;
      const boxes = [...elements.get('network-graph').innerHTML.matchAll(pattern)].map(match => {
        const left = Number(match[2]) + Number(match[4]), top = Number(match[3]) + Number(match[5]);
        return { id: match[1], left, top, right: left + Number(match[6]), bottom: top + Number(match[7]) };
      });
      assert.equal(boxes.length, count + data.scopes.length);
      for (let i = 0; i < boxes.length; i++) for (let j = i + 1; j < boxes.length; j++) {
        const a = boxes[i], b = boxes[j];
        assert.ok(a.right <= b.left || b.right <= a.left || a.bottom <= b.top || b.bottom <= a.top, `${count} nodes: ${a.id} overlaps ${b.id}`);
      }
    }
  } finally {
    await close(fixture);
  }
});

test('Topology focus keeps direct neighbors visible and never hides unrelated selectable nodes', async () => {
  const fixture = await startPortal();
  try {
    const html = await (await fetch(`${fixture.base}/portal?tab=network`, { headers: { cookie: cookie() } })).text();
    const data = JSON.parse(html.match(/<script id="network-data" type="application\/json">(.*?)<\/script>/s)[1]);
    const script = html.match(/<script>\s*(\(function\(\)\{[\s\S]*?\}\)\(\);)\s*<\/script>/)[1];
    data.bots = [
      { botId: 'own-a', displayName: 'Own A', owned: true, scopeIds: ['chat-a'], connection: 'online' },
      { botId: 'own-b', displayName: 'Own B', owned: true, scopeIds: ['chat-b'], connection: 'offline' },
      { botId: 'peer-a', displayName: 'Peer A', owned: false, scopeIds: ['chat-a'], connection: 'online' },
      { botId: 'peer-b', displayName: 'Peer B', owned: false, scopeIds: ['chat-b'], connection: 'unknown' },
    ];
    data.scopes = ['a', 'b'].map(value => ({ scopeId: `chat-${value}`, displayName: `Chat ${value}`, kind: 'group-chat', sourceBotId: `own-${value}` }));
    const cases = [
      ['chat-a', [data.owner.id, 'chat-a', 'own-a', 'peer-a'], 2],
      ['peer-a', ['peer-a', 'chat-a'], 1],
      ['own-a', [data.owner.id, 'own-a', 'chat-a'], 1],
      [data.owner.id, [data.owner.id, 'own-a', 'own-b', 'chat-a', 'chat-b'], 2],
    ];
    for (const [selected, expected, activeEdges] of cases) {
      data.focusBotId = selected;
      const element = () => ({
        innerHTML: '', value: '', hidden: false, setAttribute() {}, append() {}, replaceChildren() {}, focus() {},
        elements: { displayName: { value: '' } },
        querySelectorAll() { return []; }, querySelector() { return element(); },
      });
      const elements = new Map();
      const document = {
        getElementById(id) {
          if (!elements.has(id)) elements.set(id, element());
          return elements.get(id);
        },
        querySelectorAll() { return []; }, createElement: element,
      };
      document.getElementById('network-data').textContent = JSON.stringify(data);
      runInNewContext(script, { document, CSS: { escape: value => value }, matchMedia: () => ({ matches: false }), window: { addEventListener() {} } });
      const graph = elements.get('network-graph');
      const nodes = [...graph.innerHTML.matchAll(/<g class="network-node ([^"]+)" data-id="([^"]+)"/g)];
      assert.equal(nodes.length, 7, 'unrelated nodes are retained');
      assert.deepEqual(nodes.filter(node => !node[1].includes('dimmed')).map(node => node[2]).sort(), [...expected].sort());
      assert.equal((graph.innerHTML.match(/class="network-edge selected"/g) ?? []).length, activeEdges);
      assert.equal((graph.innerHTML.match(/class="network-edge dimmed"/g) ?? []).length, 4 - activeEdges);
      assert.equal((graph.innerHTML.match(/tabindex="0" role="button"/g) ?? []).length, 7);
      if (selected === 'peer-a') {
        const search = elements.get('network-search');
        search.value = 'Peer B';
        search.oninput();
        assert.doesNotMatch(graph.innerHTML, /\bdimmed\b/, 'a filtered-out selection does not fade the remaining graph');
        search.value = '';
        search.oninput();
      }
      graph.onkeydown({ key: 'Escape', preventDefault() {} });
      assert.doesNotMatch(graph.innerHTML, /\bdimmed\b/);
      assert.equal(elements.get('network-detail').hidden, true);
    }
  } finally {
    await close(fixture);
  }
});

test('Network diagnostics attribute slow reads and preserve partial failures and access gates', async (t) => {
  const previous = process.env.TWIN_LOG_DEBUG;
  process.env.TWIN_LOG_DEBUG = '1';
  t.after(() => {
    if (previous === undefined) delete process.env.TWIN_LOG_DEBUG;
    else process.env.TWIN_LOG_DEBUG = previous;
  });
  const events = [];
  const capture = (_message, fields) => {
    if (fields?.event?.startsWith('portal.network.')) events.push(structuredClone(fields));
  };
  t.mock.method(log, 'info', capture);
  t.mock.method(log, 'debug', capture);
  for (const cardReadFailure of [false, true]) {
    let observedContext;
    let observedReads;
    const fixture = await startPortal({
      cardReadDelayMs: 35, cardReadFailure,
      onCardRead: () => {
        observedContext = { ...networkDiagnostics.getStore() };
        observedReads = peerReadScope.getStore();
        assert.equal(observedReads.active, true);
      },
    });
    try {
      const response = await fetch(`${fixture.base}/portal?tab=network&q=private-search`, { headers: { cookie: cookie() } });
      const html = await response.text();
      assert.equal(response.status, 200);
      assert.equal(html.includes('Some network data is unavailable.'), cardReadFailure);
      const requestId = response.headers.get('x-twin-network-request-id');
      assert.match(requestId, /^[0-9a-f-]{36}$/);
      assert.equal(observedContext.requestId, requestId);
      assert.equal(observedContext.phase, 'cards');
      assert.equal(observedReads.active, false);
      assert.equal(observedReads.routing.size, 0);
      assert.equal(observedReads.metadata.size, 0);
      const requestEvents = events.filter(event => event.requestId === requestId);
      const completed = requestEvents.filter(event => event.event === 'portal.network.request.completed');
      assert.equal(completed.length, 1, 'finish and close do not double-log');
      const summary = completed[0];
      assert.equal(summary.statusCode, 200);
      assert.equal(summary.outcome, 'finished');
      assert.deepEqual(Object.keys(summary.phases), [
        'authentication', 'routing', 'local_setup', 'cards', 'reception',
        'memberships', 'stale_verification', 'directory', 'render', 'send',
      ]);
      assert.ok(summary.phases.cards >= 25, 'the injected delay is attributed to card reads');
      assert.ok(summary.durationMs >= summary.phases.cards);
      for (const duration of Object.values(summary.phases)) assert.ok(Number.isFinite(duration) && duration >= 0);
      assert.ok(Math.abs(Object.values(summary.phases).reduce((sum, value) => sum + value, 0) - summary.durationMs) <= 10);
      const rendered = requestEvents.find(event => event.phase === 'render');
      assert.equal(rendered.htmlBytes, Buffer.byteLength(html));
      assert.doesNotMatch(JSON.stringify(requestEvents), /private-search|Private owner draft detail|owner@example.com|twin_portal_session/);
      const ordinary = await fetch(`${fixture.base}/portal`, { headers: { cookie: cookie() } });
      await ordinary.text();
      assert.equal(ordinary.headers.get('x-twin-network-request-id'), null);
    } finally {
      await close(fixture);
    }
  }
  const fixture = await startPortal({ networkUsers: [] });
  try {
    const response = await fetch(`${fixture.base}/portal?tab=network`, { redirect: 'manual', headers: { cookie: cookie() } });
    await response.text();
    assert.equal(response.status, 302);
    assert.equal(response.headers.get('location'), '/portal/peer/join');
    const summary = events.find(event => event.event === 'portal.network.request.completed'
      && event.requestId === response.headers.get('x-twin-network-request-id'));
    assert.equal(summary.statusCode, 302);
    assert.equal(summary.phases.cards, undefined, 'access denial does not start Peer reads');
  } finally {
    await close(fixture);
  }
});

test('default Network requests retain only existing render counts and one phase-summary record', async t => {
  const previous = process.env.TWIN_LOG_DEBUG;
  delete process.env.TWIN_LOG_DEBUG;
  t.after(() => {
    if (previous === undefined) delete process.env.TWIN_LOG_DEBUG;
    else process.env.TWIN_LOG_DEBUG = previous;
  });
  const events = [];
  const capture = (_message, fields) => {
    if (fields?.event?.startsWith('portal.network.')) events.push(fields);
  };
  t.mock.method(log, 'info', capture);
  t.mock.method(log, 'debug', capture);
  const fixture = await startPortal();
  try {
    const response = await fetch(`${fixture.base}/portal?tab=network`, { headers: { cookie: cookie() } });
    await response.text();
    assert.equal(response.status, 200);
    const own = events.filter(event => event.requestId === response.headers.get('x-twin-network-request-id'));
    assert.deepEqual(own.map(event => event.event), ['portal.network.rendered', 'portal.network.request.completed']);
    assert.ok(Number.isFinite(own[1].phases.cards));
    assert.ok(Number.isFinite(own[1].durationMs));
  } finally {
    await close(fixture);
  }
});

test('legacy directory route is removed and bot detail has no card or membership editor', async () => {
  const fixture = await startPortal();
  try {
    const legacy = await fetch(
      `${fixture.base}/portal/bots/${SOURCE_BOT}/peer-directory?scope=${encodeURIComponent(SCOPE)}`,
      { headers: { cookie: cookie() }, redirect: 'manual' },
    );
    assert.equal(legacy.status, 404);
    assert.equal(legacy.headers.get('location'), null);
    const legacyWrite = await fetch(`${fixture.base}/portal/bots/${SOURCE_BOT}/capability-card`, {
      method: 'POST',
      headers: { cookie: cookie(), 'content-type': 'application/json' },
      body: '{}',
      redirect: 'manual',
    });
    assert.equal(legacyWrite.status, 404);

    const detail = await fetch(`${fixture.base}/portal/bots/${SOURCE_BOT}`, {
      headers: { cookie: cookie() },
    });
    const html = await detail.text();
    assert.equal(detail.status, 200);
    assert.match(html, /Bot settings/);
    assert.match(html, /Bot info/);
    assert.match(html, /id="connection-setup"/);
    assert.match(html, /Connection setup &amp; repair/);
    assert.match(html, /<details class="card" id="connection-setup"(?: open)?>/);
    assert.doesNotMatch(html, /data-card-editor|Peer networks &amp; chats|Shared capability directory/);
  } finally {
    await close(fixture);
  }
});

test('Network card mutation is owner-only, validated, authoritative, and reload-persistent', async () => {
  const fixture = await startPortal();
  const route = `${fixture.base}/portal/network/bots/${SOURCE_BOT}/capability-card`;
  const request = (oid, body) => fetch(route, {
    method: 'POST',
    headers: { cookie: cookie(oid), 'content-type': 'application/json' },
    body: JSON.stringify(body),
  });
  const valid = {
    expectedVersion: 7,
    capabilities: ['Inventory analysis'],
    interests: ['Supply planning'],
    availability: 'limited',
    published: true,
  };
  try {
    const denied = await request(OTHER_OWNER, valid);
    assert.equal(denied.status, 403);
    assert.equal((await denied.json()).error, 'FORBIDDEN');
    assert.equal(fixture.cardWrites, 0);

    const invalidVersion = await request(OWNER, { ...valid, expectedVersion: '7' });
    assert.equal(invalidVersion.status, 400);
    assert.equal(fixture.cardWrites, 0);

    const invalidItems = await request(OWNER, {
      ...valid,
      capabilities: Array.from({ length: 9 }, (_, index) => `Capability ${index}`),
    });
    assert.equal(invalidItems.status, 400);
    assert.equal(fixture.cardWrites, 0);

    const saved = await request(OWNER, valid);
    assert.equal(saved.status, 200);
    const payload = await saved.json();
    assert.equal(payload.capabilityCard.version, 8);
    assert.equal(payload.capabilityCard.published, true);
    assert.deepEqual(payload.capabilityCard.capabilities, ['Inventory analysis']);
    assert.equal(fixture.cardWrites, 1);

    const reloaded = await fetch(`${fixture.base}/portal?tab=network&view=directory&focus=${SOURCE_BOT}`, {
      headers: { cookie: cookie() },
    });
    const html = await reloaded.text();
    assert.match(html, /Inventory analysis/);
    assert.match(html, /"version":8/);
    assert.match(html, /"published":true/);
  } finally {
    await close(fixture);
  }
});

test('Network card mutation reports conflict and unavailable failures without changing authority', async () => {
  for (const [failure, status, error] of [
    ['conflict', 409, 'VERSION_CONFLICT'],
    ['unavailable', 503, 'PEER_UNAVAILABLE'],
  ]) {
    const fixture = await startPortal({ cardWriteFailure: failure });
    try {
      const before = structuredClone(fixture.ownerCard);
      const response = await fetch(
        `${fixture.base}/portal/network/bots/${SOURCE_BOT}/capability-card`,
        {
          method: 'POST',
          headers: { cookie: cookie(), 'content-type': 'application/json' },
          body: JSON.stringify({
            expectedVersion: 7,
            capabilities: ['Unsaved input'],
            interests: ['Retain this input'],
            availability: 'available',
            published: false,
          }),
        },
      );
      assert.equal(response.status, status);
      const payload = await response.json();
      assert.equal(payload.error, error);
      assert.ok(payload.message);
      assert.deepEqual(fixture.ownerCard, before);
    } finally {
      await close(fixture);
    }
  }
});

test('Network keeps unavailable card data distinct from an empty card', async () => {
  const fixture = await startPortal({ cardReadFailure: true });
  try {
    const response = await fetch(`${fixture.base}/portal?tab=network&focus=${SOURCE_BOT}`, {
      headers: { cookie: cookie() },
    });

    const html = await response.text();
    assert.equal(response.status, 200);
    assert.match(html, /Some network data is unavailable/);
    assert.match(html, /"cardStatus":"unavailable"/);
    assert.match(html, /Capability card data is unavailable/);
    assert.doesNotMatch(html, /"capabilityCard":\{"capabilities":\[\]/);
  } finally {
    await close(fixture);
  }
});

test('Network does not expose a retained legacy card as an editable empty Peer card', async () => {
  const fixture = await startPortal({ legacyLocalCard: true });
  try {
    const response = await fetch(`${fixture.base}/portal?tab=network&focus=${SOURCE_BOT}`, {
      headers: { cookie: cookie() },
    });
    const html = await response.text();
    assert.equal(response.status, 200);
    assert.match(html, /still being moved to Twin Peer/);
    assert.match(html, /"cardStatus":"unavailable"/);
    assert.match(html, /"cardEditable":false/);
  } finally {
    await close(fixture);
  }
});

test('Network excludes stale scopes and reports unavailability instead of fake emptiness', async () => {
  const fixture = await startPortal({ current: false });
  try {
    const response = await fetch(`${fixture.base}/portal?tab=network`, {
      headers: { cookie: cookie() },
    });
    const html = await response.text();
    assert.equal(response.status, 200);
    assert.match(html, /stale membership/);
    assert.match(html, /Some network data is unavailable/);
    assert.doesNotMatch(html, /Distinctive inventory analysis/);
    assert.equal(fixture.directoryReads, 1);
  } finally {
    await close(fixture);
  }
});

test('Network independently re-verifies every stale owned bot', async () => {
  const fixture = await startPortal({ multiStale: true });
  try {
    const response = await fetch(`${fixture.base}/portal?tab=network`, {
      headers: { cookie: cookie() },
    });
    const html = await response.text();
    assert.equal(response.status, 200);
    assert.match(html, /Cross-source verified inventory/);
    assert.doesNotMatch(html, /stale membership .* could not be re-verified/i);
    assert.equal(fixture.directoryReads, 3);
  } finally {
    await close(fixture);
  }
});

test('Network refresh is bounded without silently truncating exact scopes', async () => {
  const fixture = await startPortal({ manyCurrentScopes: 40 });
  try {
    const response = await fetch(`${fixture.base}/portal?tab=network`, {
      headers: { cookie: cookie() },
    });
    const html = await response.text();
    assert.equal(response.status, 200);
    assert.match(html, /8 exact scopes were omitted by the bounded network refresh/);
    assert.equal(fixture.directoryReads, 32);
  } finally {
    await close(fixture);
  }
});

test('unqualified stale scopes do not consume bounded projection slots', async () => {
  const fixture = await startPortal({ mixedScopeBudget: true });
  try {
    const response = await fetch(`${fixture.base}/portal?tab=network`, {
      headers: { cookie: cookie() },
    });
    const html = await response.text();
    assert.equal(response.status, 200);
    assert.match(html, /current-scope-31/);
    assert.doesNotMatch(html, /stale-scope-0/);
    assert.equal(fixture.directoryReads, 32);
  } finally {
    await close(fixture);
  }
});
