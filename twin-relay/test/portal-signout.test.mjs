// Copyright (c) Microsoft Corporation.
// Licensed under the MIT License.

import assert from 'node:assert/strict';
import { createHmac, generateKeyPairSync } from 'node:crypto';
import { mkdtempSync, readdirSync, readFileSync, rmSync, writeFileSync } from 'node:fs';
import { tmpdir } from 'node:os';
import { join } from 'node:path';
import { execFileSync } from 'node:child_process';
import { runInNewContext } from 'node:vm';
import { get as httpGet } from 'node:http';
import https from 'node:https';
import { syncBuiltinESMExports } from 'node:module';
import test from 'node:test';
import express from 'express';
import { rateLimit } from 'express-rate-limit';
import { SignJWT } from 'jose';
import { buildAuth } from '../dist/portal/auth.js';
import { DurablePortalSessionStore, openPortalSessionStore } from '../dist/portal/session-store.js';
import { signOutPage } from '../dist/portal/signout-page.js';
import { csrfHeaders } from './fixtures/portal-session.mjs';

const oid = '00000000-0000-4000-8000-000000000001';
const secret = 'synthetic-signout-test-key';
function signed(payload, purpose = 'session') {
  const body = Buffer.from(JSON.stringify(payload)).toString('base64url');
  return `${body}.${createHmac('sha256', secret).update(purpose === 'session' ? body : `${purpose}:${body}`).digest('base64url')}`;
}
function cookie(generation, user = oid) {
  const value = signed({ oid: user, upn: 'user@example.test', name: 'Test', exp: Date.now() + 60_000,
    authMode: 'browser', ...(generation ? { generation } : {}) }, generation ? 'portal-session-v2' : 'session');
  return `twin_portal_session=${value}`;
}
async function server(t, options = {}) {
  const directory = options.directory ?? mkdtempSync(join(tmpdir(), 'portal-signout-'));
  if (!options.directory) t.after(() => rmSync(directory, { recursive: true, force: true }));
  const cfg = {
    tenantId: 'tenant', appRegClientId: 'app', twinScope: 'twin.connect',
    publicBaseUrl: 'https://portal.example.test', uamiClientId: '', cookieSecret: secret,
    registryDbPath: join(directory, 'registry.json'), runningOnAzure: false,
  };
  const auth = buildAuth(cfg, { ...options.hooks });
  const app = express();
  app.use(express.json());
  app.get('/fixture-keys', (_req, res) => res.json({ keys: options.jwks ?? [] }));
  const router = express.Router();
  router.use(rateLimit({ windowMs: 60_000, limit: 1000, validate: false }));
  auth.mountAuthRoutes(router);
  router.get('/private', auth.requireSession, (_req, res) => res.json({ ok: true }));
  router.post('/private', auth.requireSession, auth.requireCsrf, (_req, res) => res.json({ ok: true }));
  router.get('/stream', auth.requireSession, (_req, res) => {
    res.type('text/event-stream');
    res.write('data: authenticated\n\n');
  });
  app.use('/portal', router);
  const listener = await new Promise(resolve => {
    const result = app.listen(0, '127.0.0.1', () => resolve(result));
  });
  t.after(() => new Promise(resolve => listener.close(resolve)));
  const base = `http://127.0.0.1:${listener.address().port}`;
  return {
    cfg, directory, auth, base,
    get: (value) => fetch(`${base}/portal/private`, { headers: { cookie: value }, redirect: 'manual' }),
    logout: (value, extra = {}, method = 'POST') => fetch(`${base}/portal/auth/logout`, {
      method, headers: { cookie: value, origin: cfg.publicBaseUrl, 'sec-fetch-site': 'same-origin',
        ...csrfHeaders(value, secret), ...extra },
      redirect: 'manual',
    }),
  };
}

test('signed cookie cannot be replayed after Portal sign-out', async t => {
  const s = await server(t);
  const generation = await openPortalSessionStore(s.cfg).generation(oid);
  const value = cookie(generation);
  assert.equal((await s.get(value)).status, 200);
  assert.equal((await s.logout(value)).status, 200);
  assert.equal((await s.get(value)).status, 401);
});

test('logout requires the current session proof and revocation also invalidates its CSRF token', async t => {
  const s = await server(t);
  const store = openPortalSessionStore(s.cfg);
  const gen = await store.generation(oid);
  const first = cookie(gen);
  const second = `twin_portal_session=${signed({ oid, generation: gen, exp: Date.now() + 120_000 }, 'portal-session-v2')}`;
  const bootstrap = async value => {
    const response = await fetch(`${s.base}/portal/auth/csrf`, { headers: { cookie: value } });
    assert.equal(response.status, 200);
    return (await response.json()).token;
  };
  const token = await bootstrap(first);
  const other = await bootstrap(second);
  for (const proof of [undefined, 'wrong', other]) {
    const response = await fetch(`${s.base}/portal/auth/logout`, { method: 'POST', headers: {
      cookie: first, origin: s.cfg.publicBaseUrl, 'sec-fetch-site': 'same-origin',
      ...(proof === undefined ? {} : { 'x-twin-csrf': proof }),
    } });
    assert.equal(response.status, 403);
    assert.equal((await s.get(first)).status, 200, 'invalid proof must not revoke the account');
  }
  const page = await (await s.logout(first, {}, 'GET')).text();
  assert.ok(page.includes(`name="_csrf" value="${token}"`), 'logout native form also works without JavaScript');
  const response = await fetch(`${s.base}/portal/auth/logout`, { method: 'POST', headers: {
    cookie: first, origin: s.cfg.publicBaseUrl, 'sec-fetch-site': 'same-origin',
  }, body: new URLSearchParams({ _csrf: token }) });
  assert.equal(response.status, 200);
  for (const path of ['/private', '/auth/csrf']) {
    const expired = await fetch(`${s.base}/portal${path}`, { method: path === '/private' ? 'POST' : 'GET', headers: {
      cookie: first, origin: s.cfg.publicBaseUrl, 'sec-fetch-site': 'same-origin', 'x-twin-csrf': token,
    } });
    assert.equal(expired.status, 401, 'revoked cookie/proof cannot bootstrap or mutate');
  }
  const fresh = cookie(await store.generation(oid));
  assert.notEqual(await bootstrap(fresh), token);
  assert.equal((await s.logout(first)).status, 200, 'old proof allows only idempotent browser cleanup');
  assert.equal((await s.get(fresh)).status, 200, 'cleanup retry cannot revoke the newer generation');
});

test('sign-out return opens outside Teams frames but keeps top-level navigation in the same tab', () => {
  for (const state of ['confirm', 'complete', 'unavailable']) {
    const html = signOutPage(state);
    const anchor = html.match(/<a id="portal-return"([^>]*)>([^<]*)<\/a>/);
    assert.ok(anchor);
    const script = [...html.matchAll(/<script>([\s\S]*?)<\/script>/gi)].at(-1)[1];
    for (const embedded of [false, true]) {
      const attributes = Object.fromEntries([...anchor[1].matchAll(/([\w-]+)="([^"]*)"/g)]
        .map(([, name, value]) => [name, value]));
      assert.equal(attributes.target, '_blank', 'no-script fallback never navigates the blocked frame');
      const link = { textContent: anchor[2], removeAttribute: name => delete attributes[name] };
      const context = { document: { getElementById: () => link } };
      context.window = context;
      context.top = embedded ? {} : context;
      runInNewContext(script, context);
      assert.equal(attributes.href, '/portal');
      assert.equal(attributes.target, embedded ? '_blank' : undefined);
      assert.ok(attributes.rel.split(' ').includes('noopener'));
      assert.ok(attributes.rel.split(' ').includes('noreferrer'));
      assert.equal(link.textContent, embedded ? 'Open Portal in a new tab' : 'Back to Portal');
    }
  }
});

test('session cookies are revoked on another worker and in a restarted process; new sessions still work', async t => {
  const first = await server(t);
  const second = await server(t, { directory: first.directory });
  const store = openPortalSessionStore(first.cfg);
  const generation = await store.generation(oid);
  const other = `${oid.slice(0, -1)}2`;
  const otherCookie = cookie(await store.generation(other), other);
  const browser = cookie(generation);
  assert.equal((await second.get(browser)).status, 200);
  const response = await first.logout(browser);
  assert.equal(response.status, 200);
  assert.equal(response.headers.get('clear-site-data'), '"cache", "storage"');
  const cleared = response.headers.getSetCookie();
  assert.equal(cleared.length, 2);
  for (const value of cleared) assert.match(value, /HttpOnly; Secure; .*Max-Age=0/);
  assert.ok(cleared.some(value => value.startsWith('twin_portal_state=;')));
  assert.ok(cleared.some(value => value.startsWith('twin_portal_session=;')));
  assert.equal((await second.get(browser)).status, 401);
  assert.equal((await second.get(otherCookie)).status, 200);
  const next = await openPortalSessionStore(first.cfg).generation(oid);
  assert.notEqual(next, generation);
  assert.equal((await second.get(cookie(next))).status, 200);
  // Delayed/repeated logout must not revoke a newer sign-in.
  assert.equal((await second.logout(browser)).status, 200);
  assert.equal((await second.get(cookie(next))).status, 200);
  const child = `
    import { buildAuth } from ${JSON.stringify(new URL('../dist/portal/auth.js', import.meta.url).href)};
    const { cfg, cookies } = JSON.parse(process.env.PORTAL_SIGNOUT_FIXTURE);
    const auth = buildAuth(cfg);
    console.log(JSON.stringify(await Promise.all(cookies.map(async cookie =>
      Boolean(await auth.getSession({ headers: { cookie } }))))));
  `;
  const result = execFileSync(process.execPath, ['--input-type=module', '-e', child], {
    encoding: 'utf8', env: { ...process.env, PORTAL_SIGNOUT_FIXTURE: JSON.stringify({ cfg: first.cfg, cookies: [browser, cookie(next)] }) },
  });
  assert.deepEqual(JSON.parse(result.trim()), [false, true]);
});

test('GET is non-mutating; cross-site POST cannot sign out', async t => {
  const s = await server(t), store = openPortalSessionStore(s.cfg);
  const one = cookie(await store.generation(oid));
  assert.equal((await s.logout(one, {}, 'GET')).status, 200);
  assert.equal((await s.get(one)).status, 200);
  for (const headers of [{ origin: 'https://attacker.example.test' }, { 'sec-fetch-site': 'cross-site' }, { origin: '' }]) {
    assert.equal((await s.logout(one, headers)).status, 403);
    assert.equal((await s.get(one)).status, 200);
  }
  assert.equal((await s.logout(one)).status, 200);
  assert.equal((await s.get(one)).status, 401);
});

test('legacy, malformed, tampered and expired cookies never acquire a generation', async t => {
  const s = await server(t);
  const generation = 'b'.repeat(32);
  for (const value of [cookie(), cookie(generation), 'twin_portal_session=%NOTHEX', `${cookie(generation)}.extra`]) {
    assert.equal((await s.get(value)).status, 401);
  }
  const store = openPortalSessionStore(s.cfg);
  const current = await store.generation(oid);
  const payload = { oid, generation: current, exp: 1 };
  assert.equal((await s.get(`twin_portal_session=${signed(payload, 'portal-session-v2')}`)).status, 401);
  // The old HMAC domain cannot validate a new cookie (including on rollback).
  payload.exp = Date.now() + 60_000;
  assert.equal((await s.get(`twin_portal_session=${signed(payload)}`)).status, 401);
  assert.equal((await s.get(cookie(current))).status, 200);
});

test('storage failures deny requests and preserve retry credentials instead of claiming sign-out', async t => {
  const s = await server(t);
  const store = openPortalSessionStore(s.cfg);
  const generation = await store.generation(oid);
  const value = cookie(generation);
  let failure = true;
  const down = await server(t, { hooks: { sessionStore: {
    generation: (...args) => store.generation(...args),
    isCurrent: (...args) => { if (failure) throw new Error('synthetic-sensitive-storage-url'); return store.isCurrent(...args); },
    revoke: (...args) => { if (failure) throw new Error('synthetic-sensitive-storage-url'); return store.revoke(...args); },
  } } });
  const denied = await down.get(value);
  assert.equal(denied.status, 503);
  assert.ok(!(await denied.text()).includes('synthetic-sensitive-storage-url'));
  const signout = await down.logout(value);
  assert.equal(signout.status, 503);
  assert.equal(signout.headers.get('set-cookie'), null);
  assert.equal(signout.headers.get('clear-site-data'), null);
  assert.equal((await s.get(value)).status, 200);
  failure = false;
  assert.equal((await down.logout(value)).status, 200);
  assert.equal((await s.get(value)).status, 401);
});

// Azure service behavior is a test double, not live Azure evidence. Both real
// store instances must use fresh reads and ETag operations through this boundary.
function tableFixture() {
  const rows = new Map();
  let revision = 0;
  const conflict = (statusCode, code) => Object.assign(new Error(code), { statusCode, code });
  const key = (partition, row) => `${partition}/${row}`;
  const table = {
    async getEntity(partition, row) {
      const value = rows.get(key(partition, row));
      if (!value) throw conflict(404, 'ResourceNotFound');
      return structuredClone(value);
    },
    async createEntity(entity) {
      const id = key(entity.partitionKey, entity.rowKey);
      if (rows.has(id)) throw conflict(409, 'EntityAlreadyExists');
      rows.set(id, { ...entity, etag: `v${++revision}` });
    },
    async updateEntity(entity, mode, options) {
      assert.equal(mode, 'Replace');
      assert.notEqual(options.etag, '*');
      const id = key(entity.partitionKey, entity.rowKey);
      if (rows.get(id)?.etag !== options.etag) throw conflict(412, 'UpdateConditionNotSatisfied');
      rows.set(id, { ...entity, etag: `v${++revision}` });
    },
  };
  return { table, rows };
}

test('Table creation and concurrent revocation are conditional and cannot restore or revoke newer generations', async t => {
  const { table } = tableFixture();
  const first = new DurablePortalSessionStore('scope', { table });
  const second = new DurablePortalSessionStore('scope', { table: { ...table } });
  const [a, b] = await Promise.all([first.generation(oid), second.generation(oid)]);
  assert.equal(a, b, 'first-login contenders converge on the created row');
  const worker = await server(t, { hooks: { sessionStore: first } });
  const otherWorker = await server(t, { hooks: { sessionStore: second } });
  assert.equal((await otherWorker.get(cookie(a))).status, 200);
  const outcomes = await Promise.all([worker.logout(cookie(a)), otherWorker.logout(cookie(a))]);
  assert.deepEqual(outcomes.map(r => r.status), [200, 200]);
  assert.equal((await otherWorker.get(cookie(a))).status, 401);
  const current = await second.generation(oid);
  assert.notEqual(current, a);
  await first.revoke(oid, a);
  assert.equal(await second.isCurrent(oid, current), true);
  assert.equal(await new DurablePortalSessionStore('scope', { table }).isCurrent(oid, a), false);
  assert.equal(await new DurablePortalSessionStore('different-scope', { table }).isCurrent(oid, current), false);
});

test('in-flight sign-in keeps its old generation; a lost revocation acknowledgement is safely retryable', async t => {
  const { table } = tableFixture();
  const store = new DurablePortalSessionStore('scope', { table });
  const old = await store.generation(oid);
  let release, readStarted;
  const started = new Promise(resolve => { readStarted = resolve; });
  const gate = new Promise(resolve => { release = resolve; });
  const slow = new DurablePortalSessionStore('scope', { table: {
    ...table,
    async getEntity(...args) {
      const snapshot = await table.getEntity(...args);
      readStarted();
      await gate;
      return snapshot;
    },
  } });
  const issuing = slow.generation(oid);
  await started;
  await store.revoke(oid, old);
  release();
  assert.equal(await issuing, old);
  assert.equal(await store.isCurrent(oid, old), false);

  const current = await store.generation(oid);
  const uncertain = new DurablePortalSessionStore('scope', { table: {
    ...table,
    async updateEntity(...args) { await table.updateEntity(...args); throw new Error('acknowledgement lost'); },
  } });
  const s = await server(t, { hooks: { sessionStore: uncertain } });
  assert.equal((await s.logout(cookie(current))).status, 503);
  assert.equal(await store.isCurrent(oid, current), false);
  assert.equal((await s.logout(cookie(current))).status, 200);
});

test('Table missing-table, permissions and malformed state fail closed; local state is isolated by origin', async t => {
  for (const error of [
    { statusCode: 404, code: 'TableNotFound' }, { statusCode: 403, code: 'AuthorizationPermissionMismatch' },
    { statusCode: 503, code: 'ServerBusy' }, { statusCode: 404, code: 'unknown' },
  ]) {
    const store = new DurablePortalSessionStore('scope', { table: { getEntity: async () => { throw error; } } });
    await assert.rejects(store.generation(oid));
    await assert.rejects(store.isCurrent(oid, 'a'.repeat(32)));
    await assert.rejects(store.revoke(oid, 'a'.repeat(32)));
  }
  const malformed = new DurablePortalSessionStore('scope', { table: { getEntity: async () => ({ generation: 'bad', etag: '*' }) } });
  await assert.rejects(malformed.generation(oid), /Invalid Portal session state/);
  const s = await server(t), store = openPortalSessionStore(s.cfg);
  const value = await store.generation(oid);
  assert.equal(await openPortalSessionStore({ ...s.cfg, publicBaseUrl: 'https://other.example.test' }).isCurrent(oid, value), false);
  assert.throws(() => openPortalSessionStore({ ...s.cfg, runningOnAzure: true }, {}), /Table backend/);
  assert.throws(() => openPortalSessionStore(s.cfg, { TWIN_REGISTRY_BACKEND: 'table' }), /TWIN_TABLE_ENDPOINT/);
  const path = join(s.directory, 'portal-sessions', readdirSync(join(s.directory, 'portal-sessions'))[0]);
  const persisted = readFileSync(path, 'utf8');
  assert.ok(!persisted.includes(oid) && !persisted.includes(secret));
  writeFileSync(path, '{"generation":"invalid"}');
  assert.equal((await s.get(cookie(value))).status, 503);
});

test('sign-out cleanup executes storage, CacheStorage, workers and IndexedDB cleanup and surfaces blocked deletion', async () => {
  const html = signOutPage('complete');
  const script = html.match(/<script>([\s\S]*?)<\/script>/i)[1];
  for (const blocked of [false, true]) {
    const calls = [], status = { textContent: '' };
    const context = {
      localStorage: { clear: () => calls.push('local') },
      sessionStorage: { clear: () => calls.push('session') },
      caches: { keys: async () => ['private'], delete: async key => { calls.push(key); return true; } },
      navigator: { serviceWorker: { getRegistrations: async () => [{ unregister: async () => calls.push('worker') }] } },
      indexedDB: {
        databases: async () => [{ name: 'offline' }],
        deleteDatabase: name => {
          calls.push(name);
          const request = {};
          queueMicrotask(() => blocked ? request.onblocked() : request.onsuccess());
          return request;
        },
      },
      document: { getElementById: () => status },
    };
    context.window = context;
    await runInNewContext(script, context);
    assert.deepEqual(calls.sort(), ['local', 'offline', 'private', 'session', 'worker']);
    assert.match(status.textContent, blocked ? /could not be cleared/ : /Portal data cleared/);
  }
});

test('existing cookie-authenticated streams close after remote sign-out or a stalled revalidation', { timeout: 20_000 }, async t => {
  const first = await server(t), second = await server(t, { directory: first.directory });
  const store = openPortalSessionStore(first.cfg);
  const generation = await store.generation(oid);
  let reads = 0;
  const stalled = await server(t, { hooks: { sessionStore: {
    ...store,
    isCurrent: (...args) => ++reads === 1 ? store.isCurrent(...args) : new Promise(() => {}),
  } } });
  const streams = await Promise.all([second, stalled].map(async s => {
    const response = await fetch(`${s.base}/portal/stream`, { headers: { cookie: cookie(generation) } });
    const reader = response.body.getReader();
    assert.match(new TextDecoder().decode((await reader.read()).value), /authenticated/);
    const closed = reader.read().then(result => {
      assert.equal(result.done, true);
    }, error => { assert.match(error.message, /terminated|aborted|closed/i); });
    return { closed };
  }));
  assert.equal((await first.logout(cookie(generation))).status, 200);
  await Promise.all(streams.map(stream => stream.closed));
});

test('OIDC callback persists the generation before issuing cookies, and fresh SSO works after sign-out', async t => {
  const { privateKey, publicKey } = generateKeyPairSync('rsa', { modulusLength: 2048 });
  const jwk = { ...publicKey.export({ format: 'jwk' }), kid: 'signout-fixture', alg: 'RS256' };
  const s = await server(t, { jwks: [jwk] });
  const idToken = await new SignJWT({ oid, preferred_username: 'user@example.test', name: 'Test' })
    .setProtectedHeader({ alg: 'RS256', kid: jwk.kid })
    .setIssuer('https://login.microsoftonline.com/tenant/v2.0').setAudience('app').setExpirationTime('1m').sign(privateKey);
  const originalGet = https.get;
  https.get = (url, options) => {
    assert.equal(url, 'https://login.microsoftonline.com/tenant/discovery/v2.0/keys');
    return httpGet(`${s.base}/fixture-keys`, options);
  };
  syncBuiltinESMExports();
  t.after(() => { https.get = originalGet; syncBuiltinESMExports(); });
  const originalFetch = globalThis.fetch;
  t.mock.method(globalThis, 'fetch', (url, options) => {
    if (new URL(url).hostname === '127.0.0.1') return originalFetch(url, options);
    assert.equal(url, 'https://login.microsoftonline.com/tenant/oauth2/v2.0/token');
    return Promise.resolve(Response.json({ id_token: idToken }));
  });
  const login = async instance => {
    const start = await new Promise((resolve, reject) => {
      httpGet(`${instance.base}/portal/private`, {
        headers: { accept: 'text/html', 'sec-fetch-mode': 'navigate', 'sec-fetch-dest': 'document' },
      }, response => { response.resume(); resolve(response); }).on('error', reject);
    });
    assert.equal(start.statusCode, 302);
    const stateCookie = start.headers['set-cookie'].find(value => value.startsWith('twin_portal_state=')).split(';')[0];
    const state = JSON.parse(Buffer.from(stateCookie.split('=')[1].split('.')[0], 'base64url')).state;
    return fetch(`${instance.base}/portal/auth/callback?code=fixture&state=${state}`,
      { redirect: 'manual', headers: { cookie: stateCookie } });
  };
  let previous;
  for (let attempt = 0; attempt < 2; attempt++) {
    const response = await login(s);
    assert.equal(response.status, 302);
    const value = response.headers.getSetCookie().find(value => value.startsWith('twin_portal_session=')).split(';')[0];
    const payload = JSON.parse(Buffer.from(value.split('=')[1].split('.')[0], 'base64url'));
    assert.equal(await openPortalSessionStore(s.cfg).isCurrent(oid, payload.generation), true);
    if (previous) {
      assert.notEqual(payload.generation, previous);
    }
    previous = payload.generation;
    assert.equal((await s.get(value)).status, 200);
    assert.equal((await s.logout(value)).status, 200);
    assert.equal((await s.get(value)).status, 401);
  }
  const unavailable = await server(t, { hooks: { sessionStore: {
    generation: async () => { throw new Error('synthetic private error'); },
  } } });
  const failed = await login(unavailable);
  assert.equal(failed.status, 503);
  assert.equal(failed.headers.get('set-cookie'), null, 'never issue an unpersisted cookie');
});
