// Copyright (c) Microsoft Corporation.
// Licensed under the MIT License.

import assert from 'node:assert/strict';
import { mkdtemp, rm } from 'node:fs/promises';
import { tmpdir } from 'node:os';
import { join } from 'node:path';
import test from 'node:test';
import {
  BrokerTokenSource,
  ChainedTokenSource,
  createBrokerCredential,
} from '../dist/auth/interactive-source.js';
import { InteractiveSignInRequired } from '../dist/auth/az-cli-source.js';
import { buildHandshakeAuth } from '../dist/relay/client.js';

const cfg = {
  relayUrl: 'https://test-relay.example',
  botAppId: 'bot',
  tenantId: '22222222-2222-4222-8222-222222222222',
  clientId: '11111111-1111-4111-8111-111111111111',
  expectedOid: '33333333-3333-4333-8333-333333333333',
  expectedUpn: 'owner@contoso.example',
};
const azureToken = { accessToken: 'azure-test-token', expiresAt: Date.now() + 60_000 };
function idToken(overrides = {}) {
  const claims = {
    tid: cfg.tenantId, oid: cfg.expectedOid, aud: cfg.clientId,
    iss: `https://login.microsoftonline.com/${cfg.tenantId}/v2.0`,
    sub: 'subject', exp: Math.floor(Date.now() / 1000) + 60,
    ...overrides,
  };
  return `${Buffer.from('{"alg":"RS256"}').toString('base64url')}.${Buffer.from(JSON.stringify(claims)).toString('base64url')}.fixture`;
}
const interactionRequired = (code = 'interaction_required') =>
  Object.assign(new Error('interaction required'), { errorCode: code });
const azureUnavailable = { getToken: async () => { throw new InteractiveSignInRequired('Azure CLI needs login'); } };
const tokens = overrides => ({ idToken: idToken(overrides), accessToken: 'userinfo-token' });
const sessionResponse = async () => Response.json({ token: 'session-token', expiresAt: Date.now() + 15 * 60_000 });
function source(factory, fetchImpl = sessionResponse) {
  return new BrokerTokenSource(cfg, factory, fetchImpl);
}

test('native MSAL broker is primary and falls back to optional Azure CLI only when silent MSAL fails', async () => {
  let azCalled = 0;
  const workingBroker = source(async () => ({
    async getTokens(interactive) {
      assert.equal(interactive, false);
      return tokens();
    },
  }));
  const chain = new ChainedTokenSource(workingBroker, { getToken: async () => { azCalled++; return azureToken; } });
  assert.equal(chain.interactiveAvailable, true);
  assert.equal(new ChainedTokenSource(null, { getToken: async () => azureToken }).interactiveAvailable, false);
  const tok = await chain.getToken();
  assert.equal(tok.tokenType, 'wam-session');
  assert.equal(chain.lastPath, 'broker');
  assert.equal(azCalled, 0);

  const failingBroker = source(async () => ({
    async getTokens() { throw Object.assign(new Error('interaction required'), { errorCode: 'interaction_required' }); },
  }));
  const fallbackChain = new ChainedTokenSource(failingBroker, { getToken: async () => { azCalled++; return azureToken; } });
  assert.equal(await fallbackChain.getToken(), azureToken);
  assert.equal(fallbackChain.lastPath, 'az');
  assert.equal(azCalled, 1);
});

test('cross-platform fallback obtains an OIDC token silently without explicit login', async () => {
  const requests = [];
  const broker = source(async () => ({
    async getTokens(interactive) { requests.push(interactive); return tokens(); },
  }));
  const chain = new ChainedTokenSource(broker, azureUnavailable);
  const token = await chain.getToken();
  assert.equal(token.tokenType, 'wam-session');
  assert.equal(token.oid, cfg.expectedOid);
  assert.equal(chain.lastPath, 'broker');
  await chain.getToken();
  assert.deepEqual(requests, [false]);
  assert.equal(buildHandshakeAuth({ token: token.accessToken, tokenType: token.tokenType, botAppId: 'bot' }).tokenType, 'wam-session');
  assert.equal(buildHandshakeAuth({ token: azureToken.accessToken, botAppId: 'bot' }).tokenType, undefined);
});

test('background requests never prompt; one explicit sign-in consumes its interactive result', async t => {
  t.mock.timers.enable({ apis: ['Date'], now: Date.now() });
  let prompts = 0;
  let requireInteraction = true;
  const broker = source(async () => ({
    async getTokens(interactive) {
      if (interactive) { prompts++; requireInteraction = false; }
      if (requireInteraction) throw interactionRequired();
      return tokens();
    },
  }));
  const chain = new ChainedTokenSource(broker, azureUnavailable);
  await assert.rejects(chain.getToken(), InteractiveSignInRequired);
  assert.equal(prompts, 0);
  chain.enableInteractive();
  await chain.getToken();
  assert.equal(prompts, 1);
  requireInteraction = true;
  t.mock.timers.tick(15 * 60_000);
  await assert.rejects(chain.getToken(), InteractiveSignInRequired);
  assert.equal(prompts, 1);
});

test('unexpected accounts, audiences, tenants and expired ID tokens fail explicitly', async () => {
  for (const overrides of [
    { oid: 'another-owner' }, { aud: 'another-client' }, { tid: 'another-tenant' },
    { iss: 'https://another-issuer.invalid' }, { exp: 0 },
  ]) {
    const broker = source(async () => ({
      getTokens: async () => tokens(overrides),
    }));
    await assert.rejects(broker.getToken());
    assert.equal(broker.lastPath, 'none');
  }
});

test('native failures and cancellation are not hidden or retried interactively', async () => {
  const failure = Object.assign(new Error('native policy rejected'), { errorCode: 'platform_broker_error' });
  const broker = source(async () => ({ getTokens: async () => { throw failure; } }));
  const chain = new ChainedTokenSource(broker, azureUnavailable);
  chain.enableInteractive();
  await assert.rejects(chain.getToken(), err => err === failure);
  await assert.rejects(chain.getToken(), err => err === failure);
});

test('credential reset forgets the selected path but does not call Windows sign-out', async () => {
  let initialized = 0;
  const broker = source(async () => {
    initialized++;
    return { getTokens: async () => tokens() };
  });
  await broker.getToken();
  await broker.clearCache();
  await broker.getToken();
  assert.equal(initialized, 2);
});

test('session renewal uses UserInfo access token, not a fresh ID token, after ID expiry', async t => {
  t.mock.timers.enable({ apis: ['Date'], now: Date.now() });
  const originalTokens = tokens();
  const calls = [];
  const broker = source(async () => ({
    getTokens: async () => originalTokens,
  }), async (url, options) => {
    calls.push({ url: String(url), body: JSON.parse(options.body) });
    return sessionResponse();
  });
  await broker.getToken();
  t.mock.timers.tick(14 * 60_000);
  const renewed = await broker.getToken();
  assert.equal(renewed.tokenType, 'wam-session');
  assert.equal(calls.length, 2);
  assert.ok(calls[0].url.endsWith('/login'));
  assert.equal(calls[0].body.idToken, originalTokens.idToken);
  assert.ok(calls[1].url.endsWith('/renew'));
  assert.equal(calls[1].body.sessionToken, 'session-token');
  assert.equal(calls[1].body.idToken, undefined);
  assert.equal(calls[1].body.accessToken, 'userinfo-token');
});

test('session errors and invalid responses remain explicit', async () => {
  for (const response of [
    new Response('Not found', { status: 404 }),
    Response.json({ error: 'OIDC_POLICY_REJECTED' }, { status: 401 }),
    Response.json({ token: 'bad', expiresAt: 0 }),
  ]) {
    const broker = source(async () => ({ getTokens: async () => tokens() }), async () => response);
    await assert.rejects(broker.getToken());
    assert.equal(broker.lastPath, 'none');
  }
});

test('rejected sessions and explicit Sign in trigger an exchange instead of returning cached credentials', async () => {
  const calls = [];
  const broker = source(async () => ({ getTokens: async () => tokens() }), async (url) => {
    calls.push(String(url));
    return sessionResponse();
  });
  const chain = new ChainedTokenSource(broker, azureUnavailable);
  await chain.getToken();
  await chain.getToken();
  assert.equal(calls.length, 1);
  chain.invalidateRejectedToken();
  await chain.ensureToken();
  assert.equal(calls.length, 2);
  chain.enableInteractive();
  await chain.getToken();
  assert.equal(calls.length, 3);
  assert.ok(calls[0].endsWith('/login'));
  assert.ok(calls[1].endsWith('/renew'));
  assert.ok(calls[2].endsWith('/renew'));
});

test('rejected expired lease retains renewable login across the ID-token expiry gap', async t => {
  t.mock.timers.enable({ apis: ['Date'], now: Date.now() });
  const cached = tokens();
  const calls = [];
  const broker = source(async () => ({ getTokens: async () => cached }), async (url) => {
    calls.push(String(url));
    return sessionResponse();
  });
  const chain = new ChainedTokenSource(broker, azureUnavailable);
  await chain.getToken();
  t.mock.timers.tick(16 * 60_000);
  chain.invalidateRejectedToken();
  assert.equal((await chain.ensureToken()).tokenType, 'wam-session');
  assert.ok(calls[1].endsWith('/renew'));
  assert.equal(calls.length, 2);
});

test('invalidated relay signing key reacquires login once when the ID token is still valid', async () => {
  const calls = [];
  const broker = source(async () => ({ getTokens: async () => tokens() }), async (url) => {
    calls.push(String(url));
    return String(url).endsWith('/renew')
      ? Response.json({ error: 'INVALID_TOKEN' }, { status: 401 }) : sessionResponse();
  });
  await broker.getToken();
  broker.invalidateRejectedToken();
  assert.equal((await broker.getToken()).tokenType, 'wam-session');
  assert.deepEqual(calls.map(url => url.split('/').at(-1)), ['login', 'renew', 'login']);
});

test('8-hour boundary or relay restart silently force-refreshes expired ID token and re-runs /login without prompting', async t => {
  t.mock.timers.enable({ apis: ['Date'], now: Date.now() });
  let cached = tokens();
  let prompts = 0;
  const silentCalls = [];
  const httpCalls = [];
  let rejectRenewal = false;
  const broker = source(async () => ({
    async getTokens(interactive, options) {
      if (interactive) {
        prompts++;
        cached = tokens();
        return cached;
      }
      silentCalls.push(Boolean(options?.forceRefresh));
      if (options?.forceRefresh) {
        cached = tokens({ exp: Math.floor(Date.now() / 1000) + 3600 });
      }
      return cached;
    },
  }), async (url, options) => {
    const action = String(url).split('/').at(-1);
    httpCalls.push({ action, body: JSON.parse(options.body) });
    if (rejectRenewal && action === 'renew') {
      return Response.json({ error: 'INVALID_TOKEN' }, { status: 401 });
    }
    return sessionResponse();
  });
  const chain = new ChainedTokenSource(broker, azureUnavailable);
  await chain.getToken();
  // Advance past 8h wam-session login boundary (and well past 1h ID token expiry)
  t.mock.timers.tick(8 * 60 * 60_000 + 60_000);
  rejectRenewal = true;
  const refreshed = await chain.getToken();
  assert.equal(refreshed.tokenType, 'wam-session');
  assert.equal(prompts, 0, 'must not trigger interactive sign-in when silent forceRefresh succeeds');
  assert.deepEqual(silentCalls, [false, false, true]);
  assert.deepEqual(httpCalls.map(c => c.action), ['login', 'renew', 'login']);
  assert.equal(httpCalls[2].body.idToken, cached.idToken);
});

test('relay restart rejecting /renew then stale /login silently force-refreshes once and recovers', async () => {
  let version = 1;
  const silentCalls = [];
  const httpCalls = [];
  const broker = source(async () => ({
    async getTokens(_interactive, options) {
      silentCalls.push(Boolean(options?.forceRefresh));
      if (options?.forceRefresh) version = 2;
      return { idToken: idToken(), accessToken: `access-v${version}` };
    },
  }), async (url, options) => {
    const action = String(url).split('/').at(-1);
    const body = JSON.parse(options.body);
    httpCalls.push({ action, accessToken: body.accessToken });
    if (action === 'renew') return Response.json({ error: 'INVALID_TOKEN' }, { status: 401 });
    if (httpCalls.length === 3 && body.accessToken === 'access-v1') {
      return Response.json({ error: 'INVALID_TOKEN' }, { status: 401 });
    }
    return sessionResponse();
  });
  await broker.getToken();
  broker.invalidateRejectedToken();
  const recovered = await broker.getToken();
  assert.equal(recovered.tokenType, 'wam-session');
  assert.deepEqual(silentCalls, [false, false, true]);
  assert.deepEqual(httpCalls.map(c => `${c.action}:${c.accessToken}`), [
    'login:access-v1',
    'renew:access-v1',
    'login:access-v1',
    'login:access-v2',
  ]);
});

test('initial boot with expired cached ID token force-refreshes silently before /login', async t => {
  t.mock.timers.enable({ apis: ['Date'], now: Date.now() });
  const silentCalls = [];
  const broker = source(async () => ({
    async getTokens(_interactive, options) {
      silentCalls.push(Boolean(options?.forceRefresh));
      return options?.forceRefresh
        ? tokens({ exp: Math.floor(Date.now() / 1000) + 3600 })
        : tokens({ exp: Math.floor(Date.now() / 1000) - 10 });
    },
  }));
  const res = await broker.getToken();
  assert.equal(res.tokenType, 'wam-session');
  assert.deepEqual(silentCalls, [false, true]);
});

test('propagates InteractiveSignInRequired when silent forceRefresh fails with interaction_required, refresh_token_expired, or invalid_grant and recovers on explicit sign-in', async t => {
  t.mock.timers.enable({ apis: ['Date'], now: Date.now() });
  for (const errorCode of ['interaction_required', 'refresh_token_expired', 'invalid_grant']) {
    let cached = tokens();
    let prompts = 0;
    let deadRefreshToken = false;
    const broker = source(async () => ({
      async getTokens(interactive, options) {
        if (interactive) {
          prompts++;
          deadRefreshToken = false;
          cached = tokens({ exp: Math.floor(Date.now() / 1000) + 3600 });
          return cached;
        }
        if (options?.forceRefresh && deadRefreshToken) throw interactionRequired(errorCode);
        return cached;
      },
    }), async (url) => {
      return String(url).endsWith('/renew')
        ? Response.json({ error: 'INVALID_TOKEN' }, { status: 401 })
        : sessionResponse();
    });
    const chain = new ChainedTokenSource(broker, azureUnavailable);
    await chain.getToken();
    t.mock.timers.tick(8 * 60 * 60_000 + 60_000);
    deadRefreshToken = true;
    await assert.rejects(chain.getToken(), InteractiveSignInRequired);
    assert.equal(prompts, 0, `must not auto-prompt on ${errorCode}`);

    // Explicit user sign-in must recover even after a dead persisted refresh token (e.g. invalid_grant / AADSTS700082).
    chain.enableInteractive();
    const recovered = await chain.getToken();
    assert.equal(recovered.tokenType, 'wam-session');
    assert.equal(prompts, 1, `explicit sign-in must recover after ${errorCode}`);
  }
});

test('invalid login with expired cached ID preserves sign-in requirement and explicit native reauthentication', async t => {
  t.mock.timers.enable({ apis: ['Date'], now: Date.now() });
  let cached = tokens(), prompts = 0, rejectRenewal = false;
  const calls = [];
  const broker = source(async () => ({
    async getTokens(interactive) {
      if (interactive) { prompts++; cached = tokens(); }
      return cached;
    },
  }), async url => {
    calls.push(String(url).split('/').at(-1));
    return rejectRenewal && String(url).endsWith('/renew')
      ? Response.json({ error: 'INVALID_TOKEN' }, { status: 401 }) : sessionResponse();
  });
  const chain = new ChainedTokenSource(broker, azureUnavailable);
  await chain.getToken();
  t.mock.timers.tick(16 * 60_000);
  rejectRenewal = true;
  chain.invalidateRejectedToken();
  await assert.rejects(chain.ensureToken(), InteractiveSignInRequired);
  assert.equal(prompts, 0);
  chain.enableInteractive();
  assert.equal((await chain.getToken()).tokenType, 'wam-session');
  assert.equal(prompts, 1);
  assert.deepEqual(calls, ['login', 'renew', 'login']);
});

test('createBrokerCredential configures PersistenceCachePlugin, loopback PKCE on macOS/Linux, and never auto-opens browser silently', async t => {
  const cacheDir = await mkdtemp(join(tmpdir(), 'twin-msal-cache-'));
  t.after(() => rm(cacheDir, { recursive: true, force: true }));

  const persistenceConfigs = [];
  const pcaConfigs = [];
  const silentRequests = [];
  const interactiveRequests = [];
  const openedUrls = [];
  let cachedAccounts = [];

  class FakePersistenceCachePlugin {
    constructor(persistence) { this.persistence = persistence; }
  }
  class FakeNativeBrokerPlugin {
    constructor() { this.isBrokerAvailable = false; }
  }
  class FakePCA {
    constructor(config) { pcaConfigs.push(config); }
    async getAllAccounts() { return cachedAccounts; }
    async acquireTokenSilent(req) {
      silentRequests.push(req);
      return tokens();
    }
    async acquireTokenInteractive(req) {
      interactiveRequests.push(req);
      await req.openBrowser('https://login.microsoftonline.com/authorize?test=1');
      cachedAccounts = [{ tenantId: cfg.tenantId, localAccountId: cfg.expectedOid }];
      return tokens();
    }
  }

  const fakeLoadMsal = async () => ({
    PublicClientApplication: FakePCA,
    NativeBrokerPlugin: FakeNativeBrokerPlugin,
    PersistenceCreator: {
      async createPersistence(pCfg) {
        persistenceConfigs.push(pCfg);
        return { kind: 'fake-os-persistence' };
      },
    },
    PersistenceCachePlugin: FakePersistenceCachePlugin,
    DataProtectionScope: { CurrentUser: 'CurrentUser' },
  });

  // 1. macOS / Linux host: loopback PKCE + persistent cache, silent fails without opening browser when no account cached
  const cred = await createBrokerCredential(
    { ...cfg, cacheDir },
    {
      platform: 'darwin',
      openUrl: async (url) => { openedUrls.push(url); },
      loadMsal: fakeLoadMsal,
    },
  );
  assert.equal(persistenceConfigs.length, 1);
  assert.equal(persistenceConfigs[0].cachePath, join(cacheDir, 'msal-token-cache.bin'));
  assert.equal(persistenceConfigs[0].usePlaintextFileOnLinux, false);
  assert.equal(persistenceConfigs[0].accountName, `${cfg.tenantId}:${cfg.clientId}:${cfg.botAppId}`);
  assert.ok(pcaConfigs[0].cache?.cachePlugin instanceof FakePersistenceCachePlugin);
  assert.equal(pcaConfigs[0].broker, undefined);

  await assert.rejects(() => cred.getTokens(false), InteractiveSignInRequired);
  assert.equal(openedUrls.length, 0, 'silent boot must never open browser');

  // 2. Explicit interactive sign-in uses loopback PKCE with openid/profile/offline_access and opens verified HTTPS URL
  const interactiveRes = await cred.getTokens(true);
  assert.ok(interactiveRes.idToken && interactiveRes.accessToken);
  assert.deepEqual(interactiveRequests[0].scopes, ['openid', 'profile', 'offline_access']);
  assert.equal(interactiveRequests[0].prompt, 'select_account');
  assert.deepEqual(openedUrls, ['https://login.microsoftonline.com/authorize?test=1']);

  // 3. Subsequent silent refresh with forceRefresh: true calls acquireTokenSilent with cached account
  const silentRes = await cred.getTokens(false, { forceRefresh: true });
  assert.ok(silentRes.idToken && silentRes.accessToken);
  assert.equal(silentRequests.length, 1);
  assert.equal(silentRequests[0].forceRefresh, true);
  assert.deepEqual(silentRequests[0].scopes, ['openid', 'profile', 'offline_access']);
  assert.equal(silentRequests[0].account.localAccountId, cfg.expectedOid);
});

test('createBrokerCredential on Windows prefers WAM when available and falls back to loopback PKCE + safe in-memory cache when unavailable', async t => {
  const cacheDir = await mkdtemp(join(tmpdir(), 'twin-msal-win-'));
  t.after(() => rm(cacheDir, { recursive: true, force: true }));

  const pcaConfigs = [];
  const interactiveCalls = [];
  let brokerAvailable = true;

  class FakePersistenceCachePlugin {
    constructor(persistence) { this.persistence = persistence; }
  }
  class FakeNativeBrokerPlugin {
    constructor() { this.isBrokerAvailable = brokerAvailable; }
  }
  class FakePCA {
    constructor(config) { pcaConfigs.push(config); }
    async getAllAccounts() { return []; }
    async acquireTokenInteractive(req) {
      interactiveCalls.push(req);
      return tokens();
    }
    async acquireTokenSilent() { return tokens(); }
  }

  // WAM available on win32 -> wires nativeBrokerPlugin and uses prompt:'none' on silent cold boot
  const wamCred = await createBrokerCredential(
    { ...cfg, cacheDir },
    {
      platform: 'win32',
      loadMsal: async () => ({
        PublicClientApplication: FakePCA,
        NativeBrokerPlugin: FakeNativeBrokerPlugin,
        PersistenceCreator: { async createPersistence() { return {}; } },
        PersistenceCachePlugin: FakePersistenceCachePlugin,
        DataProtectionScope: { CurrentUser: 'CurrentUser' },
      }),
    },
  );
  assert.ok(pcaConfigs[0].broker?.nativeBrokerPlugin instanceof FakeNativeBrokerPlugin);
  await wamCred.getTokens(false);
  assert.equal(interactiveCalls[0].prompt, 'none');
  assert.deepEqual(interactiveCalls[0].scopes, ['openid', 'profile', 'offline_access']);

  // WAM unavailable on win32 + persistence failure (e.g. headless Linux libsecret error) -> falls back cleanly
  brokerAvailable = false;
  const fallbackCred = await createBrokerCredential(
    { ...cfg, cacheDir },
    {
      platform: 'win32',
      loadMsal: async () => ({
        PublicClientApplication: FakePCA,
        NativeBrokerPlugin: FakeNativeBrokerPlugin,
        PersistenceCreator: {
          async createPersistence() { throw new Error('libsecret unavailable'); },
        },
        PersistenceCachePlugin: FakePersistenceCachePlugin,
        DataProtectionScope: { CurrentUser: 'CurrentUser' },
      }),
    },
  );
  assert.equal(pcaConfigs[1].broker, undefined);
  assert.equal(pcaConfigs[1].cache, undefined);
  await assert.rejects(() => fallbackCred.getTokens(false), InteractiveSignInRequired);
});

test('createBrokerCredential integrates with real @azure/msal-node and PersistenceCachePlugin without prompting silently', async t => {
  const cacheDir = await mkdtemp(join(tmpdir(), 'twin-msal-real-'));
  t.after(() => rm(cacheDir, { recursive: true, force: true }));

  let browserOpened = false;
  const cred = await createBrokerCredential(
    { ...cfg, cacheDir },
    {
      platform: 'linux',
      openUrl: async () => { browserOpened = true; },
    },
  );
  await assert.rejects(() => cred.getTokens(false), InteractiveSignInRequired);
  assert.equal(browserOpened, false, 'real MSAL silent boot with empty persistent cache must never open browser');
});
