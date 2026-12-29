// Copyright (c) Microsoft Corporation.
// Licensed under the MIT License.

import assert from 'node:assert/strict';
import { createHmac, generateKeyPairSync } from 'node:crypto';
import { get as httpGet } from 'node:http';
import https from 'node:https';
import { syncBuiltinESMExports } from 'node:module';
import test from 'node:test';
import { runInNewContext } from 'node:vm';
import { generation, sessionStore, csrfHeaders } from './fixtures/portal-session.mjs';
import express from 'express';
import { rateLimit } from 'express-rate-limit';
import { SignJWT } from 'jose';
import { buildPortalRouter } from '../dist/portal/routes.js';
import { renderPortalNetwork } from '../dist/portal/network-page.js';
import { buildAuth } from '../dist/portal/auth.js';
import { createProductPagesRouter, serveHandbookFavicon } from '../dist/portal/handbook.js';
import { AzureOps } from '../dist/portal/azure-ops.js';
import { DefaultAzureCredential } from '@azure/identity';
import { buildTeamsZip } from '../dist/portal/teams-zip.js';
import { BotsRepo } from '../dist/registry/bots-repo.js';
import JSZip from 'jszip';
import sharp from 'sharp';
import {
  configureRelayHttp,
  mountRelayNotFound,
  PORTAL_CSP,
  RELAY_DEFAULT_CSP,
  RELAY_PERMISSIONS_POLICY,
  WHATS_NEW_CSP,
} from '../dist/http.js';

test('shared Relay HTTP middleware parses JSON requests', async t => {
  const app = express();
  configureRelayHttp(app);
  app.post('/probe', (req, res) => res.json(req.body));
  const server = app.listen(0, '127.0.0.1');
  await new Promise(resolve => server.once('listening', resolve));
  t.after(() => new Promise(resolve => server.close(resolve)));
  const base = `http://127.0.0.1:${server.address().port}`, body = '{"probe":"original stream"}';
  const res = await fetch(`${base}/probe`, { method: 'POST', headers: { 'Content-Type': 'application/json' },
    body, signal: AbortSignal.timeout(3000) }).then(response => response.json());
  assert.deepEqual(res, JSON.parse(body));
});

test('shared Relay HTTP middleware suppresses X-Powered-By and enforces global security headers on static and 404 routes', async t => {
  const app = express();
  configureRelayHttp(app);
  app.get('/api/health', (_req, res) => res.json({ status: 'ok' }));
  app.get('/portal', (_req, res) => res.send('ok'));
  app.get('/favicon.svg', rateLimit({ windowMs: 60_000, limit: 600, validate: false }), serveHandbookFavicon);
  app.get('/agent/missing-static', (_req, _res, next) => next(Object.assign(new Error('ENOENT'), { status: 404 })));
  mountRelayNotFound(app);
  const server = app.listen(0, '127.0.0.1');
  await new Promise(resolve => server.once('listening', resolve));
  t.after(() => new Promise(resolve => server.close(resolve)));
  const base = `http://127.0.0.1:${server.address().port}`;
  for (const [path, status, expectedCsp] of [
    ['/api/health', 200, RELAY_DEFAULT_CSP],
    ['/portal', 200, PORTAL_CSP],
    ['/favicon.svg', 200, "default-src 'none'; base-uri 'none'; form-action 'none'; frame-ancestors 'none'; sandbox"],
    ['/agent/missing-static', 404, RELAY_DEFAULT_CSP],
    ['/portal/not-found', 404, RELAY_DEFAULT_CSP],
    ['/.git/index', 404, RELAY_DEFAULT_CSP],
    ['/robots.txt', 404, RELAY_DEFAULT_CSP],
    ['/sitemap.xml', 404, RELAY_DEFAULT_CSP],
  ]) {
    const res = await fetch(base + path, { signal: AbortSignal.timeout(3000) });
    assert.equal(res.status, status, path);
    assert.equal(res.headers.get('x-powered-by'), null, `${path} should not emit X-Powered-By`);
    assert.equal(res.headers.get('strict-transport-security'), 'max-age=31536000', path);
    assert.equal(res.headers.get('x-content-type-options'), 'nosniff', path);
    const actualCsp = res.headers.get('content-security-policy') ?? '';
    if (expectedCsp === PORTAL_CSP) {
      assert.match(actualCsp, /script-src 'nonce-[^']+' 'strict-dynamic'/, path);
      assert.match(actualCsp, /require-trusted-types-for 'script'/, path);
    } else {
      assert.equal(actualCsp, `${RELAY_DEFAULT_CSP}; sandbox`, path);
    }
    assert.equal(res.headers.get('permissions-policy'), RELAY_PERMISSIONS_POLICY, path);
    assert.equal(res.headers.get('cross-origin-resource-policy'), 'same-origin', path);
    assert.equal(res.headers.get('cross-origin-opener-policy'), null, `${path} omits COOP for SSO/Teams compatibility`);
    assert.equal(res.headers.get('cross-origin-embedder-policy'), null, `${path} omits COEP for Dev Tunnel/Teams compatibility`);
  }
});

const USER = '00000000-0000-4000-8000-000000000001';
const ADMIN = '00000000-0000-4000-8000-000000000002';
const BOT = '00000000-0000-4000-8000-000000000003';
const secret = 'routing-integration-unit-test-only';
// Explicitly used by positive cloud-cookie mutations, not by negative/protocol/tunnel requests.
const cloudOriginHeaders = { origin: 'https://zero.example.test', 'sec-fetch-site': 'same-origin' };
function signed(payload, purpose = '') {
  payload = { ...payload, generation };
  const body = Buffer.from(JSON.stringify(payload)).toString('base64url');
  return `${body}.${createHmac('sha256', secret).update((purpose || 'portal-session-v2:') + body).digest('base64url')}`;
}
function cookie(oid) {
  return `twin_portal_session=${signed({ oid, name: 'Fixture', upn: `${oid}@example.test`, exp: Date.now() + 60_000, authMode: 'browser' })}`;
}
function cookieWriteHeaders(oid) {
  const value = cookie(oid);
  return { cookie: value, ...cloudOriginHeaders, ...csrfHeaders(value, secret) };
}
async function fixture(t, jwk) {
  const state = {
    enabled: true, bypass: false, allocations: 0, created: [], creatorAllowed: true,
    commands: 0, peerReads: 0, networkEligible: false,
    routingCalls: [], rejectRouting: false, signIns: [],
    connection: { connected: false, caps: [] },
  };
  const cfg = {
    tenantId: 'tenant', appRegClientId: 'app', twinScope: 'twin.connect',
    publicBaseUrl: 'https://zero.example.test', cookieSecret: secret,
    admins: [ADMIN], uamiClientId: '',
    azureSubscriptionId: 'subscription', azureResourceGroup: 'rg-test', azureRegion: 'eastus2',
    peerEnabled: true,
  };
  const routingStore = new Proxy({
    getSettings: async () => ({ enabled: state.enabled, defaultInstanceId: '1', revision: 'r1' }),
    getInstance: async instanceId => ({ instanceId, baseUrl: instanceId === '0' ? cfg.publicBaseUrl : 'https://one.example.test' }),
    isBypassed: async () => state.bypass,
    getRoute: async () => null,
    assignRoute: async (userOid, instanceId, source) => { state.allocations++; return { userOid, instanceId, source, createdAt: new Date().toISOString() }; },
    resolveUserRoute: async (userOid, _identity, defaultInstanceId) =>
      routingStore.assignRoute(userOid, defaultInstanceId, 'auto'),
    listInstances: async () => [],
    listRouteRules: async () => [],
    listBypassRules: async () => [],
  }, {
    get(target, name) {
      return (...args) => {
        state.routingCalls.push(name);
        assert.equal(state.rejectRouting, false, `unexpected routing call: ${String(name)}`);
        return target[name](...args);
      };
    },
  });
  const repo = {
    reload: async () => {},
    getByBotAppId: id => state.created.find(b => b.botAppId === id) ?? null,
    listByOwnerOid: oid => state.created.filter(b => b.ownerOid === oid),
    refreshOwnerOnSignIn: async () => {},
    create: async row => { state.created.push(row); return row; },
    listAll: () => state.created,
    listActive: () => state.created,
  };
  const snapshot = { agentAuthMode: 'legacy', botOfflineAutoReply: 'offline', revision: 'test:1' };
  const note = { slug: 'fixture', title: 'Fixture', body: 'Note', category: 'guide', status: 'published',
    createdAt: 1, updatedAt: 1, createdBy: 'Fixture', updatedBy: 'Fixture' };
  const notes = { reload: async () => {}, recentPublished: () => [], list: () => [note], get: slug => slug === note.slug ? note : null };
  const app = express();
  configureRelayHttp(app);
  app.get('/fixture-keys', (_req, res) => res.json({ keys: [jwk] }));
  app.use('/portal', buildPortalRouter({
    cfg, repo, routingStore, instanceId: '0',
    authFactory: (config, hooks) => buildAuth(config, { ...hooks, sessionStore }),
    settings: { get: () => ({ allowedCreators: state.creatorAllowed ? [USER] : [], dbAdmins: [],
      networkUsers: state.networkEligible ? [USER, ADMIN] : [] }) },
    adminSettings: { reload: async () => snapshot, getCached: () => snapshot, readTeamsManifestTemplate: async () => undefined },
    users: { upsertSignIn: async user => { state.signIns.push(user); }, listAll: () => [] },
    notes,
    getConnectionInfo: () => state.connection,
    onRegistryChange() {}, kickBot() {}, sendCommand() { state.commands++; return true; },
    readPeerCapabilityCard: async () => { state.peerReads++; return undefined; },
    readPeerReception: async () => { state.peerReads++; return false; },
    readPeerMemberships: async () => { state.peerReads++; return []; },
    readPeerDirectory: async () => { assert.fail('No scopes in this fixture'); },
  }));
  app.use(createProductPagesRouter(buildAuth(cfg, { sessionStore }).requireSession));
  const listener = await new Promise(resolve => {
    const listener = app.listen(0, '127.0.0.1', () => resolve(listener));
  });
  t.after(() => new Promise(resolve => listener.close(resolve)));
  return { app, cfg, state, repo, snapshot, listener, base: `http://127.0.0.1:${listener.address().port}` };
}
function registration() {
  const form = new FormData();
  for (const [key, value] of Object.entries({ mode: 'manual', displayName: 'Fixture bot', botAppId: BOT, consent: '1' })) form.set(key, value);
  return form;
}

test('session CSRF tokens bind the exact pre-upgrade cookie and protect JSON, forms and multipart before effects', async t => {
  const { base, state } = await fixture(t);
  state.enabled = false;
  state.created.push({ botAppId: BOT, ownerOid: USER });
  state.connection = { connected: true, caps: ['update'] };
  const cookies = [cookie(USER),
    `twin_portal_session=${signed({ oid: USER, upn: 'same-owner@example.test', name: 'Another session',
      exp: Date.now() + 120_000 })}`];
  const tokens = [];
  for (const value of cookies) {
    const response = await fetch(`${base}/portal/auth/csrf`, { headers: { cookie: value } });
    assert.equal(response.status, 200);
    assert.match(response.headers.get('cache-control'), /no-store/);
    const { token } = await response.json();
    assert.match(token, /^[A-Za-z0-9_-]{43}$/);
    assert.equal(token, csrfHeaders(value, secret)['x-twin-csrf']);
    tokens.push(token);
  }
  assert.equal(new Set(tokens).size, 2, 'same owner/generation is not a shared CSRF constant');
  const path = `${base}/portal/bots/${BOT}/update`;
  for (let i = 0; i < cookies.length; i++) {
    for (const token of [undefined, '', 'bad', tokens[(i + 1) % tokens.length]]) {
      for (const method of ['POST', 'PUT', 'PATCH', 'DELETE']) {
        const response = await fetch(path, { method, headers: {
          cookie: cookies[i], ...cloudOriginHeaders, 'content-type': 'application/json',
          ...(token === undefined ? {} : { 'x-twin-csrf': token }),
        }, body: '{}' });
        assert.equal(response.status, 403);
        assert.deepEqual(await response.json(), { error: 'invalid CSRF token; reload the page and retry' });
        assert.equal(state.commands, 0);
      }
    }
  }
  assert.equal((await fetch(path, { method: 'POST', headers: {
    cookie: cookies[0], ...cloudOriginHeaders, 'x-twin-csrf': tokens[0],
    'content-type': 'application/json', accept: 'application/json',
  }, body: '{}' })).status, 202);
  const body = new URLSearchParams({ _csrf: tokens[0] });
  const form = await fetch(path, { method: 'POST', redirect: 'manual',
    headers: { cookie: cookies[0], ...cloudOriginHeaders, accept: 'text/html' }, body });
  assert.equal(form.status, 302, 'native URL-encoded form proof is accepted');
  const badForm = await fetch(path, { method: 'POST', headers: {
    cookie: cookies[0], ...cloudOriginHeaders,
  }, body: new URLSearchParams({ _csrf: tokens[1] }) });
  assert.equal(badForm.status, 403);
  assert.equal(state.commands, 2);
  // An invalid multipart part would produce a Multer error if parsing ran first.
  const upload = new FormData();
  upload.append('_csrf', tokens[0]);
  upload.append('unexpected-file', new Blob(['not an icon']), 'bad.txt');
  const rejected = await fetch(`${base}/portal/register`, { method: 'POST',
    headers: { cookie: cookies[0], ...cloudOriginHeaders }, body: upload });
  assert.equal(rejected.status, 403, 'body-only multipart proof is rejected before upload parsing');
  assert.match((await rejected.json()).error, /CSRF/);
  state.created.length = 0;
  const accepted = await fetch(`${base}/portal/register`, { method: 'POST',
    headers: { cookie: cookies[0], ...cloudOriginHeaders, 'x-twin-csrf': tokens[0], 'X-Twin-Registration': 'async' },
    body: registration() });
  assert.equal(accepted.status, 201);
  assert.equal((await accepted.json()).status, 'succeeded');
  assert.equal(state.created.length, 1, 'manual multipart connects via the existing async UI, no Azure work');
  const page = await fetch(`${base}/portal/register`, { headers: { cookie: cookies[0] } });
  assert.ok((await page.text()).includes(JSON.stringify(tokens[0])), 'ordinary reload bootstraps the old cookie');
  assert.equal((await fetch(`${base}/portal/auth/csrf`, { headers: { 'x-twin-csrf': tokens[0] } })).status, 401,
    'CSRF proof alone is not authentication');
  const expiredAt = Date.now() + 180_000;
  t.mock.method(Date, 'now', () => expiredAt);
  assert.equal((await fetch(path, { method: 'POST', headers: {
    cookie: cookies[0], ...cloudOriginHeaders, 'x-twin-csrf': tokens[0],
  } })).status, 401, 'the proof cannot extend the cookie lifetime');
});

test('Portal WA-6 cookie mutations require both metadata headers before side effects', async t => {
  const { base, state } = await fixture(t);
  state.enabled = false;
  state.created.push({ botAppId: BOT, ownerOid: USER });
  state.connection = { connected: true, caps: ['update'] };
  const path = `${base}/portal/bots/${BOT}/update`;
  const noModeCookie = `twin_portal_session=${signed({ oid: USER, upn: 'owner@example.test', name: 'Owner', exp: Date.now() + 60_000 })}`;
  for (const session of [cookie(USER), noModeCookie]) {
    for (const metadata of [
      {}, { origin: cloudOriginHeaders.origin }, { 'sec-fetch-site': 'same-origin' },
      { ...cloudOriginHeaders, origin: 'https://other.example.test' },
      { ...cloudOriginHeaders, origin: 'null' },
      { ...cloudOriginHeaders, 'sec-fetch-site': 'same-site' },
      { ...cloudOriginHeaders, 'sec-fetch-site': 'cross-site' },
      { authorization: 'Bearer not-a-credential' },
    ]) {
      for (const method of ['POST', 'PUT', 'PATCH', 'DELETE']) {
        const response = await fetch(path, { method, headers: { cookie: session, ...metadata } });
        assert.equal(response.status, 403, `${method} ${JSON.stringify(metadata)}`);
        assert.deepEqual(await response.json(), { error: 'cross-site request blocked' });
      }
    }
    assert.equal(state.commands, 0);
  }
  // Native form, multipart and JSON XHR all carry the same browser metadata.
  for (const [body, extra, status] of [
    [new URLSearchParams({}), { accept: 'text/html' }, 302],
    [new FormData(), { accept: 'text/html' }, 302],
    ['{}', { accept: 'application/json', 'content-type': 'application/json' }, 202],
  ]) {
    const response = await fetch(path, { method: 'POST', redirect: 'manual', body,
      headers: { ...cookieWriteHeaders(USER), ...extra } });
    assert.equal(response.status, status);
    await response.text();
  }
  assert.equal(state.commands, 3);
  assert.equal((await fetch(path, { method: 'POST',
    headers: { ...cookieWriteHeaders(ADMIN), accept: 'application/json' } })).status, 403);
  assert.equal(state.commands, 3, 'metadata does not grant ownership');
  for (const method of ['GET', 'HEAD', 'OPTIONS']) {
    assert.equal((await fetch(`${base}/portal/guides?format=json`, { method, headers: { cookie: cookie(USER) } })).status, 200);
  }
  const oldBody = Buffer.from(JSON.stringify({ oid: USER, exp: Date.now() + 60_000 })).toString('base64url');
  const legacy = `${oldBody}.${createHmac('sha256', secret).update(oldBody).digest('base64url')}`;
  assert.equal((await fetch(path, { method: 'POST', headers: {
    cookie: `twin_portal_session=${legacy}`, ...cloudOriginHeaders,
  } })).status, 401, 'old generation-less signatures remain rejected');
});

test('Portal WA-6 mutation quota shares verified cookie/bearer OID but excludes safe reads and Console', async t => {
  const { privateKey, publicKey } = generateKeyPairSync('rsa', { modulusLength: 2048 });
  const jwk = { ...publicKey.export({ format: 'jwk' }), kid: 'quota-fixture', alg: 'RS256' };
  const { base, state } = await fixture(t, jwk);
  state.enabled = false;
  state.created.push({ botAppId: BOT, ownerOid: USER });
  state.connection = { connected: true, caps: ['update'] };
  const token = await new SignJWT({ oid: USER, tid: 'tenant', scp: 'twin.connect' })
    .setProtectedHeader({ alg: 'RS256', kid: jwk.kid })
    .setIssuer('https://login.microsoftonline.com/tenant/v2.0')
    .setAudience('app').setExpirationTime('5m').sign(privateKey);
  const originalGet = https.get;
  https.get = (url, options) => {
    assert.equal(url, 'https://login.microsoftonline.com/tenant/discovery/v2.0/keys');
    return httpGet(`${base}/fixture-keys`, options);
  };
  syncBuiltinESMExports();
  t.after(() => { https.get = originalGet; syncBuiltinESMExports(); });
  const path = `${base}/portal/bots/${BOT}/update`;
  const send = headers => fetch(path, { method: 'POST', headers: { accept: 'application/json', ...headers } });
  const bearer = { authorization: `Bearer ${token}` };
  assert.equal((await send({ authorization: 'Bearer invalid' })).status, 401);
  assert.equal((await send({ cookie: cookie(USER), ...cloudOriginHeaders, ...bearer })).status, 403,
    'otherwise-valid metadata plus a valid bearer cannot exempt the winning cookie from its token');
  for (let i = 0; i < 60; i++) {
    const auth = i % 2 === 0 ? bearer : cookieWriteHeaders(USER);
    assert.equal((await send({ ...auth, 'x-forwarded-for': `192.0.2.${i}` })).status, 202);
  }
  assert.equal(state.commands, 60);
  const blocked = await send(bearer);
  assert.equal(blocked.status, 429);
  assert.ok(Number(blocked.headers.get('retry-after')) >= 1 && Number(blocked.headers.get('retry-after')) <= 60);
  assert.match(blocked.headers.get('cache-control'), /no-store/);
  assert.match((await blocked.json()).error, /Retry after/);
  const form = await fetch(`${base}/portal/register`, { method: 'POST',
    headers: { ...cookieWriteHeaders(USER), accept: 'text/html' } });
  assert.equal(form.status, 429, 'different cloud routes share the mutation bucket');
  assert.match(await form.text(), /Retry after/);
  assert.equal(state.commands, 60);
  assert.equal((await send({ cookie: cookie(USER), ...bearer })).status, 403,
    'bearer header does not bypass metadata when a cookie wins authentication');
  assert.equal((await send(cookieWriteHeaders(ADMIN))).status, 403,
    'another owner still reaches the ownership gate, not this quota');
  for (let i = 0; i < 65; i++) {
    assert.equal((await fetch(`${base}/portal/guides?format=json`, { headers: { cookie: cookie(USER) } })).status, 200);
  }
  const later = Date.now() + 60_001;
  t.mock.method(Date, 'now', () => later);
  assert.equal((await send(cookieWriteHeaders(USER))).status, 202);
  assert.equal(state.commands, 61, 'expiry resets the fixed window');
});

test('Portal WA-6 Network GET and HEAD quota stops Peer fanout independently of mutations', async t => {
  const { base, state } = await fixture(t);
  state.enabled = false;
  state.networkEligible = true;
  state.created.push({ botAppId: BOT, ownerOid: USER, displayName: 'Fixture bot' });
  state.connection = { connected: true, caps: ['update'] };
  for (let i = 0; i < 20; i++) {
    const response = await fetch(`${base}/portal?tab=bots&tab=network&environment=${i % 2 ? 'test' : 'prod'}&q=${i}`, {
      method: i % 2 ? 'HEAD' : 'GET', headers: { cookie: cookie(USER) },
    });
    assert.equal(response.status, 200);
    await response.text();
  }
  assert.equal(state.peerReads, 60);
  for (const path of ['/portal', '/portal/', '/portal//']) {
    for (const method of ['GET', 'HEAD']) {
      const blocked = await fetch(`${base}${path}?tab=network`, { method, headers: { cookie: cookie(USER) } });
      assert.equal(blocked.status, 429, `${method} ${path} must share the render quota`);
      assert.ok(Number(blocked.headers.get('retry-after')) > 0);
      await blocked.text();
      assert.equal(state.peerReads, 60, `${method} ${path} rejection must precede Peer reads`);
    }
  }
  assert.equal((await fetch(`${base}/portal?tab=bots`, { headers: { cookie: cookie(USER) } })).status, 200);
  assert.equal((await fetch(`${base}/portal/bots/${BOT}/update`, { method: 'POST',
    headers: { ...cookieWriteHeaders(USER), accept: 'application/json' } })).status, 202);
  const later = Date.now() + 60_001;
  t.mock.method(Date, 'now', () => later);
  for (const method of ['GET', 'HEAD']) {
    assert.equal((await fetch(`${base}/portal//?tab=network`, { method, headers: { cookie: cookie(USER) } })).status, 200);
  }
  assert.equal(state.peerReads, 66, 'aliases render normally after the shared quota resets');
});

test('Portal WA-6 owner tracking is capped without evicting quotas and clears on expiry', async t => {
  const { base } = await fixture(t);
  let now = Date.now();
  t.mock.method(Date, 'now', () => now);
  // Unknown cloud mutation returns 404 after admission; no Azure or bot action.
  const request = async oid => {
    const response = await fetch(`${base}/portal/not-a-route`, { method: 'POST',
      headers: cookieWriteHeaders(oid) });
    await response.text();
    return response;
  };
  for (let batch = 0; batch < 100; batch++) {
    await Promise.all(Array.from({ length: 100 }, async (_, i) => {
      const oid = `12345678-1234-4234-8234-${String(batch * 100 + i).padStart(12, '0')}`;
      assert.equal((await request(oid)).status, 404);
    }));
  }
  assert.equal((await request(USER)).status, 429, 'new owner cannot grow the map beyond 10,000');
  const existing = '12345678-1234-4234-8234-000000000000';
  for (let i = 1; i < 60; i++) assert.equal((await request(existing)).status, 404);
  assert.equal((await request(existing)).status, 429, 'capacity rejection did not evict/reset existing quota');
  now += 60_001;
  assert.equal((await request(USER)).status, 404, 'expiry frees owner slots');
  assert.equal((await request(existing)).status, 404, 'expiry also resets prior owner counts');
});

test('Portal WA-1 protects authenticated HTML, JSON, auth redirects and failures', async t => {
  const { base, state, snapshot } = await fixture(t);
  state.enabled = false;
  snapshot.botOfflineAutoReply = 'private fixture setting '.repeat(100);
  for (const [path, oid, status, accept] of [
    ['/', USER, 200, 'text/html'],
    ['/portal?flash=wa1-reflected-message', USER, 200, 'text/html'],
    ['/portal/register', USER, 200, 'text/html'],
    ['/portal/guides', USER, 200, 'text/html'],
    ['/portal/admin/settings', ADMIN, 200, 'application/json'],
    ['/portal/bots/missing', USER, 404, 'text/html'],
    ['/portal/register/status/missing', USER, 404, 'application/json'],
    ['/portal/auth/callback', undefined, 400, 'text/html'],
    ['/portal/auth/logout', undefined, 200, 'text/html'],
    ['/portal', undefined, 401, 'text/html'],
  ]) {
    const response = await fetch(base + path, {
      redirect: 'manual',
      headers: {
        accept, 'accept-encoding': 'gzip', 'sec-fetch-mode': 'navigate', 'sec-fetch-dest': 'document',
        ...(oid ? { cookie: cookie(oid) } : {}),
      },
    });
    const body = await response.text();
    assert.equal(response.status, status, path);
    assert.equal(response.headers.get('x-powered-by'), null, path);
    assert.equal(response.headers.get('x-content-type-options'), 'nosniff', path);
    assert.equal(response.headers.get('strict-transport-security'), 'max-age=31536000', path);
    assert.equal(response.headers.get('permissions-policy'), RELAY_PERMISSIONS_POLICY, path);
    const actualCsp = response.headers.get('content-security-policy') ?? '';
    if (path === '/portal/auth/callback') {
      assert.equal(actualCsp, `${RELAY_DEFAULT_CSP}; sandbox`, path);
    } else {
      assert.match(actualCsp, /script-src 'nonce-[^']+' 'strict-dynamic'/, path);
      assert.match(actualCsp, /require-trusted-types-for 'script'/, path);
    }
    assert.equal(
      response.headers.get('cross-origin-resource-policy'),
      'same-origin',
      path,
    );
    assert.match(response.headers.get('cache-control'), /no-store/, path);
    assert.equal(response.headers.get('content-encoding'), null, path);
    if (path.includes('wa1-reflected-message')) {
      assert.match(body, /wa1-reflected-message/);
      assert.match(body, /Fixture/);
      assert.ok(Buffer.byteLength(body) > 1024, 'exercise a normally compressible personalized page');
    }
    if (accept === 'application/json' && status === 200) {
      assert.ok(Buffer.byteLength(body) > 1024, 'exercise a normally compressible authenticated API');
      assert.equal(JSON.parse(body).botOfflineAutoReply, snapshot.botOfflineAutoReply);
    }
  }
  const redirect = await new Promise((resolve, reject) => {
    httpGet(`${base}/portal`, {
      headers: { accept: 'text/html', 'sec-fetch-mode': 'navigate', 'sec-fetch-dest': 'document' },
    }, response => { response.resume(); resolve(response); }).on('error', reject);
  });
  assert.equal(redirect.statusCode, 302);
  assert.match(redirect.headers['cache-control'], /no-store/);
  assert.match(redirect.headers['content-security-policy'] ?? '', /script-src 'nonce-[^']+' 'strict-dynamic'/);
  assert.match(redirect.headers['content-security-policy'] ?? '', /require-trusted-types-for 'script'/);
  assert.equal(redirect.headers['x-content-type-options'], 'nosniff');
  assert.equal(redirect.headers['strict-transport-security'], 'max-age=31536000');
  assert.equal(redirect.headers['permissions-policy'], RELAY_PERMISSIONS_POLICY);
  assert.equal(redirect.headers['cross-origin-resource-policy'], 'same-origin');
});

test('Portal WA-1 preserves public assets, Console tunnel policy, unrelated compression and SSE', async t => {
  const { app, base, state } = await fixture(t);
  state.enabled = false;
  state.created.push({ botAppId: BOT, ownerOid: USER });
  const text = 'shared non-personal asset '.repeat(200);
  app.get('/fixture-public', (_req, res) => res.type('text/plain').send(text));
  state.proxyHandler = (req, res) => {
    if (req.path.endsWith('/events')) {
      res.set('Cache-Control', 'no-store').type('text/event-stream').send(`data: ${text}\n\n`);
    } else {
      res.set('Cache-Control', 'private, max-age=300').type('text/javascript').send(text);
    }
  };
  const headers = { cookie: cookie(USER), 'accept-encoding': 'gzip' };
  for (const [path, cache] of [
    ['/portal/preset-icons/robot/color-thumb.png', 'public, max-age=86400'],
    ['/portal/guidance-assets/upload-custom-app.png', 'public, max-age=86400'],
  ]) {
    const response = await fetch(base + path, { headers });
    await response.arrayBuffer();
    assert.equal(response.status, 200, path);
    assert.equal(response.headers.get('cache-control'), cache, path);
    assert.equal(response.headers.get('x-content-type-options'), 'nosniff', path);
    if (path.endsWith('.js')) assert.equal(response.headers.get('content-encoding'), 'gzip');
  }
  const missing = await fetch(`${base}/portal/guidance-assets/wa1-missing.png`, { headers });
  await missing.text();
  assert.equal(missing.status, 500);
  assert.match(missing.headers.get('cache-control'), /no-store/);

  const icon = await fetch(`${base}/portal/bots/${BOT}/icon/color`, { headers });
  await icon.arrayBuffer();
  assert.equal(icon.status, 200);
  assert.equal(icon.headers.get('cache-control'), 'private, no-store');

  const unrelated = await fetch(`${base}/fixture-public`, { headers });
  assert.equal(await unrelated.text(), text);
  assert.equal(unrelated.headers.get('content-encoding'), 'gzip');
  assert.equal(unrelated.headers.get('cache-control'), null);
  assert.equal(unrelated.headers.get('strict-transport-security'), 'max-age=31536000');
  assert.equal(unrelated.headers.get('x-content-type-options'), 'nosniff');
  assert.equal(unrelated.headers.get('permissions-policy'), RELAY_PERMISSIONS_POLICY);
  assert.equal(unrelated.headers.get('cross-origin-resource-policy'), 'same-origin');
  assert.equal(unrelated.headers.get('content-security-policy'), `${RELAY_DEFAULT_CSP}; sandbox`);

  // Relay API endpoints (/api/*, /peer/*) and JSON / no-store responses must never be compressed.
  const largePayload = { status: 'ok', detail: 'relay api payload '.repeat(200) };
  app.get('/api/fixture-health', (_req, res) => res.json(largePayload));
  const subApi = express.Router();
  subApi.get('/plain', (_req, res) => res.set('Cache-Control', 'public, max-age=60').type('text/plain').send(text));
  app.use('/api/sub', subApi);
  app.get('/peer/fixture-status', (_req, res) => res.type('text/plain').send(text));
  app.get('/fixture-json', (_req, res) => res.json(largePayload));
  app.get('/fixture-no-store', (_req, res) => res.set('Cache-Control', 'no-store').type('text/plain').send(text));

  for (const [path, expectNoStore] of [
    ['/api/fixture-health', true],
    ['/api/sub/plain', false],
    ['/peer/fixture-status', true],
    ['/fixture-json', false],
    ['/fixture-no-store', true],
  ]) {
    const res = await fetch(base + path, { headers });
    const body = await res.text();
    assert.equal(res.status, 200, path);
    assert.ok(Buffer.byteLength(body) > 1024, `${path} should exceed compression threshold`);
    assert.equal(res.headers.get('content-encoding'), null, `${path} must not be compressed`);
    if (expectNoStore) {
      assert.match(res.headers.get('cache-control') ?? '', /\bno-store\b/, path);
    }
  }
});

test('Portal WA-5 rejects unsupported methods and does not expose parser or route exceptions', async t => {
  const { base, state, repo } = await fixture(t);
  state.enabled = false;
  for (const method of ['TRACE', 'PROPFIND']) {
    const response = await new Promise((resolve, reject) => {
      const request = httpGet(`${base}/portal`, { method }, result => {
        let body = '';
        result.setEncoding('utf8');
        result.on('data', chunk => { body += chunk; });
        result.on('end', () => resolve({ status: result.statusCode, headers: result.headers, body }));
      });
      request.on('error', reject);
    });
    assert.equal(response.status, 405);
    assert.equal(response.headers.allow, 'GET, HEAD, POST, PUT, PATCH, DELETE, OPTIONS');
    assert.equal(JSON.parse(response.body).error, 'METHOD_NOT_ALLOWED');
  }
  const invalid = await fetch(`${base}/portal/admin/settings`, {
    method: 'POST', headers: { cookie: cookie(ADMIN), 'Content-Type': 'application/json' },
    body: '{"private_marker":',
  });
  assert.equal(invalid.status, 400);
  assert.deepEqual(await invalid.json(), { error: 'INVALID_REQUEST_BODY' });
  const jsonp = await fetch(`${base}/portal/admin/settings?callback=wa5InjectedCallback`, {
    headers: { cookie: cookie(ADMIN), Accept: 'application/json' },
  });
  assert.equal(jsonp.status, 200);
  assert.match(jsonp.headers.get('content-type'), /application\/json/);
  assert.equal((await jsonp.json()).ok, true);
  t.mock.method(repo, 'listByOwnerOid', () => { throw new Error('internal-host-and-sensitive-config-marker'); });
  const failed = await fetch(`${base}/portal`, { headers: { cookie: cookie(USER) } });
  assert.equal(failed.status, 500);
  const body = await failed.text();
  assert.match(body, /Server error/);
  assert.doesNotMatch(body, /internal-host-and-sensitive-config-marker|Error:|at file:/);
});

test('Portal version polling and update pages use the same shared stable source as client downloads', async t => {
  const upstream = express();
  upstream.get('/agent/version.json', (_req, res) => res.json({ version: '0.7.12' }));
  const source = await new Promise(resolve => {
    const server = upstream.listen(0, '127.0.0.1', () => resolve(server));
  });
  t.after(() => new Promise(resolve => source.close(resolve)));
  const { cfg, state, base } = await fixture(t);
  cfg.agentDistributionUrl = `http://127.0.0.1:${source.address().port}`;
  state.enabled = false;
  state.created.push({ botAppId: BOT, ownerOid: USER, displayName: 'Fixture bot', status: 'active', createdAt: 1 });
  state.connection = { connected: true, agentVersion: '0.6.8', caps: ['update'] };
  const headers = { cookie: cookie(USER) };
  const versionUrl = `${base}/portal/bots/${BOT}/version`;
  const version = await (await fetch(versionUrl, { headers })).json();
  assert.equal(version.latest, '0.7.12');
  assert.equal(version.version, '0.6.8');
  assert.equal(version.updateAvailable, true);
  for (const path of ['/portal', `/portal/bots/${BOT}`]) {
    const response = await fetch(`${base}${path}`, { headers });
    assert.equal(response.status, 200);
    assert.match(await response.text(), /0\.7\.12/);
  }
  assert.equal((await fetch(versionUrl, { headers: { cookie: cookie(ADMIN) } })).status, 403);

  const unavailable = express();
  unavailable.get('/agent/version.json', (_req, res) => res.sendStatus(503));
  const failedSource = await new Promise(resolve => {
    const server = unavailable.listen(0, '127.0.0.1', () => resolve(server));
  });
  t.after(() => new Promise(resolve => failedSource.close(resolve)));
  cfg.agentDistributionUrl = `http://127.0.0.1:${failedSource.address().port}`;
  const failed = await (await fetch(versionUrl, { headers })).json();
  assert.equal(failed.latest, null, 'source failure must not reuse cached or local stale versions');
  assert.equal(failed.updateAvailable, false);
});

test('registration GET and POST allow 100 TEST bots per creator and admin, but only 10 elsewhere', async t => {
  for (const environment of ['test', 'prod', undefined]) {
    for (const owner of [USER, ADMIN]) {
      await t.test(`${environment ?? 'unconfigured'} ${owner === ADMIN ? 'admin' : 'creator'}`, async t => {
        const previous = process.env.TWIN_ENVIRONMENT;
        if (environment === undefined) delete process.env.TWIN_ENVIRONMENT;
        else process.env.TWIN_ENVIRONMENT = environment;
        t.after(() => {
          if (previous === undefined) delete process.env.TWIN_ENVIRONMENT;
          else process.env.TWIN_ENVIRONMENT = previous;
        });
        const { base, state } = await fixture(t);
        state.enabled = false;
        const limit = environment === 'test' ? 100 : 10;
        state.created.push(...Array.from({ length: limit - 1 }, (_, i) => ({
          botAppId: `existing-${i}`, ownerOid: owner,
        })));
        const headers = { cookie: cookie(owner) };
        const page = await fetch(`${base}/portal/register`, { headers, redirect: 'manual' });
        assert.equal(page.status, 200, 'normal browser can reach registration below the limit');
        const submit = () => fetch(`${base}/portal/register`, {
          method: 'POST', headers: { ...headers, ...cloudOriginHeaders, ...csrfHeaders(headers.cookie, secret) }, redirect: 'manual', body: registration(),
        });
        const created = await submit();
        assert.equal(created.status, 302);
        assert.match(created.headers.get('location'), new RegExp(`/portal/bots/${BOT}`));
        assert.equal(state.created.length, limit, 'registration can reach the environment limit');
        for (const count of [limit, limit + 1]) {
          if (count > limit) state.created.push({ botAppId: 'existing-over-cap', ownerOid: owner });
          const get = await fetch(`${base}/portal/register`, { headers, redirect: 'manual' });
          const post = await submit();
          for (const response of [get, post]) {
            assert.equal(response.status, 302);
            assert.match(decodeURIComponent(response.headers.get('location')), new RegExp(`Soft cap reached \\(${limit} bots per user\\)`));
          }
          assert.equal(state.created.length, count, 'over-cap submission creates no additional bot');
        }
      });
    }
  }
});

test('auto registration returns a job, deduplicates concurrent/replayed creates and scopes status to owner', async t => {
  const { base, state } = await fixture(t);
  let release;
  const binding = new Promise(resolve => { release = resolve; });
  let onCreated;
  const createdOnce = new Promise(resolve => { onCreated = resolve; });
  let creates = 0;
  t.mock.method(AzureOps.prototype, 'createUami', async name => {
    creates++;
    onCreated();
    return { id: '/identity/test', name, clientId: BOT, principalId: USER };
  });
  t.mock.method(AzureOps.prototype, 'assignIdentityToThisWebApp', () => binding);
  t.mock.method(AzureOps.prototype, 'createAzureBot', async () => ({
    id: '/subscriptions/00000000-0000-4000-8000-000000000001/resourceGroups/test/providers/Microsoft.BotService/botServices/test',
    name: 'test',
  }));
  t.mock.method(AzureOps.prototype, 'enableTeamsChannel', async () => {});
  t.mock.method(AzureOps.prototype, 'refreshUamiActivityWithRetry', async () => ({ ok: false, attempts: 1 }));
  const id = '11111111-1111-4111-8111-111111111111';
  async function submit(requestId = id) {
    const form = registration();
    form.set('mode', 'auto');
    form.set('requestId', requestId);
    const response = await fetch(`${base}/portal/register`, {
      method: 'POST', headers: { ...cookieWriteHeaders(USER), 'X-Twin-Registration': 'async' }, body: form,
    });
    return { status: response.status, job: await response.json() };
  }
  const first = await submit();
  assert.equal(first.status, 202);
  assert.equal(first.job.status, 'running');
  const same = await submit();
  const otherTab = await submit('22222222-2222-4222-8222-222222222222');
  assert.equal(same.job.id, id);
  assert.equal(otherTab.job.id, id);
  await createdOnce;
  assert.equal(creates, 1);
  const url = `${base}/portal/register/status/${id}`;
  assert.equal((await fetch(url, { headers: { cookie: cookie(ADMIN) } })).status, 404);
  release();
  let done;
  for (let i = 0; i < 20; i++) {
    done = await (await fetch(url, { headers: { cookie: cookie(USER) } })).json();
    if (done.status === 'succeeded') break;
  }
  assert.equal(done.status, 'succeeded');
  assert.match(done.redirect, new RegExp(`/portal/bots/${BOT}`));
  const replay = await submit();
  assert.equal(replay.job.status, 'succeeded');
  assert.equal((await submit('22222222-2222-4222-8222-222222222222')).job.status, 'succeeded');
  assert.equal(creates, 1);
  assert.equal(state.created.length, 1);
});

test('owner workspace pages retain direct routes and scope the rail to the signed-in owner', async t => {
  const { state, base } = await fixture(t);
  state.enabled = false;
  const other = '00000000-0000-4000-8000-000000000004';
  const bot = { botAppId: BOT, ownerOid: USER, displayName: 'My <Twin>', status: 'active', createdAt: 1, revision: 'one' };
  state.created.push(bot, { ...bot, botAppId: other, ownerOid: ADMIN, displayName: 'Another owner' });
  const headers = { cookie: cookie(USER) };
  for (const [route, content] of [
    ['/portal/register', 'id="autoForm"'],
    [`/portal/bots/${BOT}`, 'id="connection-setup">'],
    [`/portal/bots/${BOT}?flash=Created&flash_kind=ok`, 'id="connection-setup" open'],
    [`/portal/bots/${BOT}/edit`, 'id="editBotForm"'],
  ]) {
    const response = await fetch(base + route, { headers, redirect: 'manual' });
    assert.equal(response.status, 200, route);
    const html = await response.text();
    assert.ok(html.includes(`data-route="${new URL(route, base).pathname}"`));
    assert.match(html, /href="\/portal\?tab=network"/, `Network opt-in navigation on ${route}`);
    assert.ok(html.includes(content));
    const rail = html.match(/<aside class="bot-rail"[\s\S]*?<\/aside>/)?.[0];
    assert.ok(rail?.includes('My &lt;Twin&gt;'));
    assert.ok(rail.includes(`href="/portal/bots/${BOT}"`));
    assert.ok(!rail.includes('Another owner'));
    assert.ok(!html.includes('id="admin-instance-open"'));
  }
  const viewer = await fetch(base + '/portal/preview/viewer', { headers: { cookie: cookie(ADMIN) } });
  assert.equal(viewer.status, 200);
  assert.doesNotMatch(await viewer.text(), /id="admin-instance-open"|class="bot-rail"|Another owner/);
});

test('Network navigation follows enrollment and eligibility on every signed-in surface, including Admin', async t => {
  const { state, snapshot, base } = await fixture(t);
  state.enabled = false;
  const headers = { cookie: cookie(ADMIN) };
  for (const [optIn, eligible] of [[false, false], [true, false], [false, true]]) {
    snapshot.peerSelfEnrollmentEnabled = optIn;
    state.networkEligible = eligible;
    for (const route of ['/portal', '/portal/guides', '/portal/admin/settings']) {
      const response = await fetch(base + route, { headers, redirect: 'manual' });
      assert.equal(response.status, 200, route);
      const header = (await response.text()).match(/<header class="owner-head">[\s\S]*?<\/header>/)?.[0];
      assert.equal(header?.includes('href="/portal?tab=network"'), optIn || eligible, route);
    }
  }
});

test('Network sample preview omits scope rename form, keeps live rename intact, and is ignored in prod', async t => {
  const execDetailHtml = (pageHtml) => {
    const dataRaw = pageHtml.match(/<script id="network-data" type="application\/json">([\s\S]*?)<\/script>/)?.[1];
    const scriptBody = pageHtml.match(/<script id="network-data"[\s\S]*?<\/script>\s*<script(?:\s+nonce="[^"]+")?>([\s\S]*?)<\/script>/)?.[1];
    assert.ok(dataRaw && scriptBody, 'rendered Network page must include data and script');
    const makeEl = () => ({
      hidden: false, value: '', innerHTML: '', textContent: '', dataset: {}, style: {},
      elements: {},
      setAttribute() {}, getAttribute() { return ''; },
      replaceChildren() { this.innerHTML = ''; },
      append() {},
      querySelector() { return makeEl(); },
      querySelectorAll() { return []; },
      addEventListener() {},
      dispatchEvent() {},
    });
    const detail = makeEl();
    detail.querySelector = (sel) => (sel === '.network-detail-close' ? makeEl() : null);
    const els = {
      'network-data': { textContent: dataRaw },
      'network-graph': makeEl(),
      'network-graph-wrap': makeEl(),
      'network-directory': makeEl(),
      'network-detail': detail,
      'network-no-results': makeEl(),
      'network-search': makeEl(),
      'network-scope': makeEl(),
      'network-availability': makeEl(),
      'network-status': makeEl(),
      'network-zoom-in': makeEl(),
      'network-zoom-out': makeEl(),
      'network-fit': makeEl(),
      'network-clear': makeEl(),
    };
    const posted = [];
    const doc = {
      getElementById: id => els[id] ?? makeEl(),
      createElement: () => makeEl(),
      querySelectorAll: () => [],
      addEventListener() {},
    };
    runInNewContext(scriptBody, {
      document: doc,
      window: { setTimeout, addEventListener() {}, location: { search: '' } },
      history: { replaceState() {} },
      matchMedia: () => ({ matches: false }),
      URL, URLSearchParams, Map, Set, JSON, Math, String, Array, Boolean, Number, Date,
      fetch: (...args) => { posted.push(args); return Promise.resolve({ ok: true, json: async () => ({}) }); },
    });
    return { detailHtml: detail.innerHTML, posted };
  };

  const prevEnv = process.env.TWIN_ENVIRONMENT;
  t.after(() => {
    if (prevEnv === undefined) delete process.env.TWIN_ENVIRONMENT;
    else process.env.TWIN_ENVIRONMENT = prevEnv;
  });

  process.env.TWIN_ENVIRONMENT = 'test';
  const { base: testBase, state: testState } = await fixture(t);
  testState.enabled = false;
  testState.networkEligible = true;
  const sampleRes = await fetch(`${testBase}/portal?tab=network&sample=1&scope=sample-design-studio`, {
    headers: { cookie: cookie(USER) },
  });
  assert.equal(sampleRes.status, 200);
  const samplePage = await sampleRes.text();
  assert.match(samplePage, /class="network-sample-bar"/);
  const samplePayload = JSON.parse(samplePage.match(/<script id="network-data" type="application\/json">([\s\S]*?)<\/script>/)[1]);
  assert.equal(samplePayload.samplePreview, true);
  samplePayload.focusBotId = null;
  samplePayload.focusScopeId = 'sample-design-studio';
  const patchedSampleHtml = samplePage.replace(
    /<script id="network-data" type="application\/json">[\s\S]*?<\/script>/,
    `<script id="network-data" type="application/json">${JSON.stringify(samplePayload)}</script>`,
  );
  const { detailHtml: sampleScopeDetail, posted: samplePosts } = execDetailHtml(patchedSampleHtml);
  assert.match(sampleScopeDetail, /Design Studio/);
  assert.match(sampleScopeDetail, /Scope renaming is disabled in read-only sample preview/);
  assert.doesNotMatch(sampleScopeDetail, /class="network-rename"|\/portal\/network\/scopes\/display-name|Save name/);
  assert.equal(samplePosts.length, 0);

  const livePage = renderPortalNetwork({
    session: { oid: USER, upn: 'user@example.com', name: 'User', csrfToken: 'tok' },
    view: {
      ownedBots: [{ botAppId: BOT, displayName: 'Live Bot' }],
      bots: [{ botId: BOT, displayName: 'Live Bot', owned: true, managedHere: true, acceptPeerMessages: true, connection: 'online', cardStatus: 'loaded', cardEditable: true, scopeIds: ['19:live@thread.v2'], capabilityCard: null }],
      scopes: [{ scopeId: '19:live@thread.v2', displayName: 'Live Room', kind: 'channel', current: true, reportedAt: '2026-12-19T00:00:00.000Z', sourceBotId: BOT }],
      warnings: [],
    },
    role: 'creator',
    isAdmin: false,
    peerEnvironment: 'prod',
    focusScopeId: '19:live@thread.v2',
    samplePreview: false,
  });
  const { detailHtml: liveScopeDetail } = execDetailHtml(livePage);
  assert.match(liveScopeDetail, /class="network-rename"/);
  assert.match(liveScopeDetail, /action="\/portal\/network\/scopes\/display-name"/);
  assert.match(liveScopeDetail, /Save name/);

  process.env.TWIN_ENVIRONMENT = 'prod';
  const { base: prodBase, state: prodState } = await fixture(t);
  prodState.enabled = false;
  prodState.networkEligible = true;
  const prodRes = await fetch(`${prodBase}/portal?tab=network&sample=1`, {
    headers: { cookie: cookie(USER) },
  });
  assert.equal(prodRes.status, 200);
  const prodPage = await prodRes.text();
  assert.doesNotMatch(prodPage, /class="network-sample-bar"|sample-design-studio/);
  const prodPayloadMatch = prodPage.match(/<script id="network-data" type="application\/json">([\s\S]*?)<\/script>/);
  if (prodPayloadMatch) {
    const prodPayload = JSON.parse(prodPayloadMatch[1]);
    assert.equal(prodPayload.samplePreview, false);
    assert.equal(prodPayload.filters.environment, 'prod');
  }
});

test('auto registration sends the exact Teams package color icon to Azure Bot Service', async t => {
  for (const mode of ['default', 'preset', 'upload', 'rejected']) {
    await t.test(mode, async t => {
      const { base, state, repo } = await fixture(t);
      const persisted = new BotsRepo({ upsertBot: async () => 'fixture' });
      t.mock.method(repo, 'create', async input => {
        const saved = await persisted.create(input);
        state.created.push(saved);
        return saved;
      });
      const uamiId = '/subscriptions/subscription/resourceGroups/rg-test/providers/Microsoft.ManagedIdentity/userAssignedIdentities/icon-test';
      t.mock.method(DefaultAzureCredential.prototype, 'getToken', async () => ({ token: 'fixture', expiresOnTimestamp: 1 }));
      t.mock.method(AzureOps.prototype, 'createUami', async name => ({
        id: uamiId, name, clientId: BOT, principalId: USER,
      }));
      t.mock.method(AzureOps.prototype, 'assignIdentityToThisWebApp', async () => {});
      t.mock.method(AzureOps.prototype, 'enableTeamsChannel', async () => {});
      t.mock.method(AzureOps.prototype, 'refreshUamiActivityWithRetry', async () => ({ ok: false, attempts: 1 }));
      const originalFetch = globalThis.fetch;
      let properties;
      t.mock.method(globalThis, 'fetch', async (url, options) => {
        if (new URL(url).origin !== 'https://management.azure.com') return originalFetch(url, options);
        assert.equal(options.method, 'PUT');
        const body = JSON.parse(options.body);
        properties = body.properties;
        if (mode === 'rejected') return Response.json({ error: { code: 'InvalidBotData', message: 'icon rejected' } }, { status: 400 });
        return Response.json({
          id: new URL(url).pathname, name: 'icon-test', properties: { endpoint: properties.endpoint },
        });
      });
      const form = registration();
      form.set('mode', 'auto');
      if (mode === 'preset') form.set('presetSlug', 'high-voltage');
      if (mode === 'upload') {
        form.set('iconMode-auto', 'upload');
        const png = await sharp({ create: { width: 192, height: 192, channels: 4, background: '#1264a3' } }).png().toBuffer();
        form.set('iconColor', new Blob([png], { type: 'image/png' }), 'custom.png');
      }
      const response = await fetch(`${base}/portal/register`, {
        method: 'POST', redirect: 'manual', headers: cookieWriteHeaders(USER), body: form,
      });
      if (mode === 'rejected') {
        assert.equal(response.status, 500);
        const page = await response.text();
        assert.match(page, /Provisioning failed/);
        assert.doesNotMatch(page, /icon rejected|ARM PUT|api-version/);
        assert.equal(state.created.length, 0);
        return;
      }
      assert.equal(response.status, 302);
      assert.match(properties.iconUrl ?? '', /^data:image\/png;base64,/);
      const input = state.created[0];
      const { buffer } = await buildTeamsZip({
        bot: input, cfg: { tenantId: 'tenant', appRegClientId: 'app', twinScope: 'twin.connect', publicBaseUrl: base },
        botHostname: 'relay.example', issuedToOid: USER,
      });
      const zip = await JSZip.loadAsync(buffer);
      assert.deepEqual(Buffer.from(properties.iconUrl.split(',')[1], 'base64'), await zip.file('color.png').async('nodebuffer'));
      assert.equal(properties.endpoint, 'https://zero.example.test/api/messages');
      assert.equal(properties.msaAppId, BOT);
      assert.equal(properties.msaAppMSIResourceId, uamiId);
    });
  }
});

test('ordinary registration stays local without routing reads, even with forceRouting', async t => {
  const { base, state } = await fixture(t);
  state.rejectRouting = true;
  const response = await fetch(`${base}/portal/register?forceRouting=true`, {
    method: 'POST', redirect: 'manual', headers: { ...cookieWriteHeaders(USER), accept: 'application/json' }, body: registration(),
  });

  test('failed identity binding ends the creation job without creating a bot or replaying writes', async t => {
    const { base, state } = await fixture(t);
    let creates = 0;
    t.mock.method(AzureOps.prototype, 'createUami', async name => {
      creates++;
      return { id: '/identity/test', name, clientId: BOT, principalId: USER };
    });
    t.mock.method(AzureOps.prototype, 'assignIdentityToThisWebApp', async () => {
      throw new Error('Identity binding was not confirmed within 15 minutes');
    });
    t.mock.method(AzureOps.prototype, 'createAzureBot', async () => assert.fail('must not continue after binding failure'));
    const id = '33333333-3333-4333-8333-333333333333';
    async function submit() {
      const form = registration();
      form.set('mode', 'auto');
      form.set('requestId', id);
      return fetch(`${base}/portal/register`, {
        method: 'POST', headers: { ...cookieWriteHeaders(USER), 'X-Twin-Registration': 'async' }, body: form,
      });
    }
    assert.equal((await submit()).status, 202);
    let result;
    for (let i = 0; i < 20; i++) {
      result = await (await fetch(`${base}/portal/register/status/${id}`, {
        headers: { cookie: cookie(USER) },
      })).json();
      if (result.status !== 'running') break;
    }
    assert.equal(result.status, 'failed');
    assert.equal(result.error, 'Provisioning failed. Check your bot list before retrying.');
    assert.equal((await (await submit()).json()).status, 'failed');
    assert.equal(creates, 1);
    assert.equal(state.created.length, 0);
  });
  assert.equal(response.status, 302);
  assert.equal(state.created[0].ownerOid, USER);
  assert.deepEqual(state.routingCalls, []);
});

test('whitelisted creator can connect without any route/home prerequisite', async t => {
  const { base, state } = await fixture(t);
  state.bypass = true;
  const response = await fetch(`${base}/portal/register`, {
    method: 'POST', redirect: 'manual', headers: cookieWriteHeaders(USER), body: registration(),
  });
  assert.equal(response.status, 302);
  assert.equal(state.allocations, 0);
  assert.equal(state.created[0].ownerOid, USER);
});

test('admin bypass can register without a home', async t => {
  const { base, state } = await fixture(t);
  const response = await fetch(`${base}/portal/register`, {
    method: 'POST', redirect: 'manual', headers: cookieWriteHeaders(ADMIN), body: registration(),
  });
  assert.equal(response.status, 302);
  assert.equal(state.allocations, 0);
});

test('bypass is not permission to create', async t => {
  const { base, state } = await fixture(t);
  state.bypass = true;
  state.creatorAllowed = false;
  const response = await fetch(`${base}/portal/register`, {
    method: 'POST', redirect: 'manual', headers: cookieWriteHeaders(USER), body: registration(),
  });
  assert.equal(response.status, 403);
  assert.equal(state.created.length, 0);
  assert.equal(state.allocations, 0);
});

test('explicit portal pages redirect, including admin pages when forced', async t => {
  const { base, state } = await fixture(t);
  const pages = [
    '/portal', '/portal/register', `/portal/bots/${BOT}`,
    '/portal/guides/collaboration', '/portal/troubleshooting', '/portal/preview/viewer',
    '/portal/admin/creators', '/portal/admin/admins', '/portal/admin/bots', '/portal/admin/users',
  ];
  for (const path of pages) {
    const response = await fetch(`${base}${path}?forceRouting=true&code=private`, {
      redirect: 'manual', headers: { cookie: cookie(ADMIN), accept: 'text/html' },
    });
    assert.equal(response.status, 302, path);
    assert.equal(response.headers.get('location'), `https://one.example.test${path}?forceRouting=true`, path);
  }
  const ordinary = await fetch(`${base}/portal/register`, { redirect: 'manual', headers: { cookie: cookie(USER) } });
  assert.equal(ordinary.headers.get('location'), 'https://one.example.test/portal/register');
  assert.ok(state.allocations > 0);
});

test('admin and whitelist page bypass, exact force flag, and global disable', async t => {
  const { base, state } = await fixture(t);
  for (const oid of [ADMIN, USER]) {
    state.bypass = oid === USER;
    for (const query of ['', '?forceRouting=false', '?forceRouting=1', '?forceRouting=True']) {
      const response = await fetch(`${base}/portal/register${query}`, {
        redirect: 'manual', headers: { cookie: cookie(oid) },
      });
      assert.equal(response.status, 200, `${oid}: ${query}`);
    }
    assert.equal(state.allocations, oid === ADMIN ? 0 : 1);
    const forced = await fetch(`${base}/portal/register?forceRouting=true`, {
      redirect: 'manual', headers: { cookie: cookie(oid) },
    });
    assert.equal(forced.headers.get('location'), 'https://one.example.test/portal/register?forceRouting=true');
  }
  state.enabled = false;
  const disabled = await fetch(`${base}/portal/register?forceRouting=true`, {
    redirect: 'manual', headers: { cookie: cookie(USER) },
  });
  assert.equal(disabled.status, 200);
  assert.equal(state.allocations, 2);
});

test('mixed settings guard HTML only, preserving each JSON selector', async t => {
  const { base, state } = await fixture(t);
  for (const path of ['/portal/admin/settings']) {
    const html = await fetch(`${base}${path}?forceRouting=true`, {
      redirect: 'manual', headers: { cookie: cookie(ADMIN), accept: 'text/html' },
    });
    assert.equal(html.headers.get('location'), `https://one.example.test${path}?forceRouting=true`, path);
    state.routingCalls.length = 0;
    state.rejectRouting = true;
    const selectors = [
      { query: '', headers: { accept: 'application/json' } },
      { query: '', headers: { 'content-type': 'application/json' } },
      { query: '&format=json', headers: {} },
    ];
    for (const selector of selectors) {
      const response = await fetch(`${base}${path}?forceRouting=true${selector.query}`, {
        redirect: 'manual', headers: { cookie: cookie(ADMIN), ...selector.headers },
      });
      assert.equal(response.status, 200, path);
      assert.equal((await response.json()).ok, true, path);
    }
    assert.deepEqual(state.routingCalls, [], path);
    state.rejectRouting = false;
  }
});

test('routing management JSON reads its business data but never resolves caller placement', async t => {
  const { base, state } = await fixture(t);
  const html = await fetch(`${base}/portal/admin/routing?forceRouting=true`, {
    redirect: 'manual', headers: { cookie: cookie(ADMIN), accept: 'text/html' },
  });
  assert.equal(html.headers.get('location'), 'https://one.example.test/portal/admin/routing?forceRouting=true');
  for (const selector of [
    { query: '&format=json', headers: {} },
    { query: '&queryformat=json', headers: {} },
    { query: '', headers: { accept: 'application/json' } },
    { query: '', headers: { 'content-type': 'application/json' } },
  ]) {
    state.routingCalls.length = 0;
    const response = await fetch(`${base}/portal/admin/routing?forceRouting=true${selector.query}`, {
      redirect: 'manual', headers: { cookie: cookie(ADMIN), ...selector.headers },
    });
    assert.equal(response.status, 200);
    assert.equal((await response.json()).ok, true);
    assert.deepEqual(state.routingCalls.sort(), ['getSettings', 'listBypassRules', 'listInstances', 'listRouteRules']);
  }
});

test('business API, static and auth protocol handlers never call the routing store', async t => {
  const { base, state } = await fixture(t);
  state.rejectRouting = true;
  state.created.push({ botAppId: BOT, ownerOid: USER });
  for (const [path, method, status, oid] of [
    [`/portal/bots/${BOT}/version`, 'GET', 200, USER],
    [`/portal/bots/${BOT}/update`, 'POST', 409, USER],
    ['/portal/admin/settings', 'GET', 403, USER],
    ['/portal/admin/settings', 'POST', 403, USER],
    ['/portal/admin/routing/users', 'GET', 403, USER],
    ['/portal/guidance-assets/upload-custom-app.png', 'GET', 200, USER],
    ['/portal/auth/callback', 'GET', 400, USER],
    ['/portal/auth/login', 'GET', 302, USER],
    ['/portal/auth/logout', 'GET', 200, USER],
  ]) {
    const response = await fetch(`${base}${path}?forceRouting=true`, {
      method, redirect: 'manual', headers: { cookie: cookie(oid), accept: 'application/json',
        ...(method === 'POST' && !path.startsWith('/portal/auth/') ? cookieWriteHeaders(oid) : {}) },
    });
    assert.equal(response.status, status, `${method} ${path}: ${await response.text()}`);
  }
  assert.deepEqual(state.routingCalls, []);
});

test('legacy agent-auth alias carries only exact forceRouting=true', async t => {
  const { base, state } = await fixture(t);
  state.rejectRouting = true;
  for (const query of ['', '?forceRouting=true', '?forceRouting=1', '?forceRouting=True']) {
    const response = await fetch(`${base}/portal/admin/agent-auth${query}`, {
      redirect: 'manual', headers: { cookie: cookie(ADMIN) },
    });
    assert.equal(response.status, 302);
    assert.equal(response.headers.get('location'), `/portal/admin/settings${query === '?forceRouting=true' ? query : ''}`);
  }
  assert.deepEqual(state.routingCalls, []);
});

test('browser callback signs in locally and returns original query before page routing', async t => {
  const { privateKey, publicKey } = generateKeyPairSync('rsa', { modulusLength: 2048 });
  const jwk = { ...publicKey.export({ format: 'jwk' }), kid: 'fixture', alg: 'RS256' };
  const { base, state } = await fixture(t, jwk);
  const idToken = await new SignJWT({ oid: USER, preferred_username: 'owner@example.test', name: 'Owner' })
    .setProtectedHeader({ alg: 'RS256', kid: 'fixture' })
    .setIssuer('https://login.microsoftonline.com/tenant/v2.0')
    .setAudience('app').setExpirationTime('1m').sign(privateKey);
  const originalGet = https.get;
  https.get = (url, options) => {
    assert.equal(url, 'https://login.microsoftonline.com/tenant/discovery/v2.0/keys');
    return httpGet(`${base}/fixture-keys`, options);
  };
  syncBuiltinESMExports();
  t.after(() => { https.get = originalGet; syncBuiltinESMExports(); });
  const originalFetch = globalThis.fetch;
  let verifier;
  t.mock.method(globalThis, 'fetch', (url, options) => {
    if (String(url).startsWith(base)) return originalFetch(url, options);
    assert.equal(url, 'https://login.microsoftonline.com/tenant/oauth2/v2.0/token');
    const body = new URLSearchParams(options.body);
    assert.equal(body.get('code_verifier'), verifier);
    assert.equal(body.get('grant_type'), 'authorization_code');
    return Promise.resolve(Response.json({ id_token: idToken }));
  });
  for (const target of ['/portal/register?mode=manual', '/portal/register?mode=manual&forceRouting=true', '/']) {
    state.routingCalls.length = 0;
    state.rejectRouting = true;
    const start = await new Promise((resolve, reject) => {
      httpGet(`${base}${target}`, {
        headers: { accept: 'text/html', 'sec-fetch-mode': 'navigate', 'sec-fetch-dest': 'document' },
      }, response => { response.resume(); resolve(response); }).on('error', reject);
    });
    assert.equal(start.statusCode, 302);
    const stateCookie = start.headers['set-cookie'].find(value => value.startsWith('twin_portal_state=')).split(';')[0];
    const stash = JSON.parse(Buffer.from(stateCookie.split('=')[1].split('.')[0], 'base64url').toString());
    assert.equal(stash.target, target);
    verifier = stash.codeVerifier;
    const callback = await fetch(`${base}/portal/auth/callback?code=fixture&state=${stash.state}`, {
      redirect: 'manual', headers: { cookie: stateCookie },
    });
    assert.equal(callback.status, 302);
    assert.equal(callback.headers.get('location'), target);
    const sessionCookie = callback.headers.getSetCookie().find(value => value.startsWith('twin_portal_session='));
    assert.ok(sessionCookie);
    assert.equal(state.signIns.at(-1).oid, USER);
    assert.deepEqual(state.routingCalls, []);
    state.creatorAllowed = target.startsWith('/portal/');
    state.rejectRouting = !target.startsWith('/portal/');
    const page = await fetch(`${base}${callback.headers.get('location')}`, {
      redirect: 'manual', headers: { cookie: sessionCookie.split(';')[0] },
    });
    if (target.startsWith('/portal/')) {
      assert.equal(page.headers.get('location'), `https://one.example.test/portal/register${target.includes('forceRouting=true') ? '?forceRouting=true' : ''}`);
    } else {
      assert.equal(page.status, 200);
      assert.equal(page.headers.get('cache-control'), 'private, no-store');
      assert.match(await page.text(), target === '/' ? /id="hero-title"/ : /id="updates"/);
      assert.deepEqual(state.routingCalls, []);
    }
  }
  assert.equal(state.signIns.length, 3);
});
