// Copyright (c) Microsoft Corporation.
// Licensed under the MIT License.

import assert from 'node:assert/strict';
import test from 'node:test';
import express from 'express';
import { rateLimit } from 'express-rate-limit';
import { get as httpGet } from 'node:http';
import { createPortalRouting, safePortalPath, forcesRouting } from '../dist/portal/routing.js';
import { buildAuth } from '../dist/portal/auth.js';

const owner = { oid: '00000000-0000-4000-8000-000000000001', upn: 'owner@example.test', name: 'Owner', exp: Date.now() + 60_000 };
const admin = { ...owner, oid: '00000000-0000-4000-8000-000000000002' };
const instances = new Map([
  ['0', { instanceId: '0', baseUrl: 'https://zero.example.test' }],
  ['1', { instanceId: '1', baseUrl: 'https://one.example.test' }],
  ['2', { instanceId: '2', baseUrl: 'https://two.example.test' }],
]);

function fixture() {
  const homes = new Map();
  const state = { settings: { enabled: true, defaultInstanceId: '1', revision: 'r1' }, bypass: false, inserts: 0 };
  const store = {
    getSettings: async () => state.settings,
    isBypassed: async () => state.bypass,
    getInstance: async id => instances.get(id) ?? null,
    getRoute: async oid => homes.get(oid) ?? null,
    assignRoute: async (oid, instanceId, source) => {
      if (!homes.has(oid)) {
        homes.set(oid, { userOid: oid, instanceId, source, createdAt: new Date().toISOString() });
        state.inserts++;
      }
      return homes.get(oid);
    },
    resolveUserRoute: async (oid, _identity, defaultInstanceId) =>
      await store.getRoute(oid) ?? store.assignRoute(oid, defaultInstanceId, 'auto'),
  };
  const guard = createPortalRouting(store, { publicBaseUrl: instances.get('0').baseUrl, instanceId: '0' }, s => s.oid === admin.oid);
  return { store, state, homes, guard };
}

async function server(t, configure) {
  const app = express();
  configure(app);
  const listener = await new Promise(resolve => {
    const listener = app.listen(0, '127.0.0.1', () => resolve(listener));
  });
  t.after(() => new Promise(resolve => listener.close(resolve)));
  return `http://127.0.0.1:${listener.address().port}`;
}

test('routing disabled or not initialized preserves current site without allocation', async () => {
  const f = fixture();
  f.state.settings.enabled = false;
  f.store.getRoute = async () => { throw new Error('must not read home'); };
  assert.equal(await f.guard.target(owner, '/portal'), null);
  f.state.settings = null;
  assert.equal(await f.guard.target(owner, '/portal'), null);
  assert.equal(f.state.inserts, 0);
});

test('admin and whitelist truly bypass without a home or allocation', async () => {
  const f = fixture();
  f.store.getSettings = async () => { throw new Error('directory unavailable'); };
  assert.equal(await f.guard.target(admin, '/portal/register'), null);
  f.store.getSettings = async () => f.state.settings;
  f.state.bypass = true;
  f.store.getRoute = async () => { throw new Error('bypass must not require home'); };
  assert.equal(await f.guard.target(owner, '/portal/register'), null);
  assert.equal(f.state.inserts, 0);
});

test('concurrent requests keep one home and default changes do not move it', async () => {
  const f = fixture();
  const result = await Promise.all([f.guard.target(owner, '/portal'), f.guard.target(owner, '/portal')]);
  assert.deepEqual(result, ['https://one.example.test/portal', 'https://one.example.test/portal']);
  assert.equal(f.state.inserts, 1);
  f.state.settings.defaultInstanceId = '2';
  assert.equal(await f.guard.target(owner, '/portal'), 'https://one.example.test/portal');
  const homeGuard = createPortalRouting(f.store, { instanceId: '1', publicBaseUrl: instances.get('1').baseUrl }, () => false);
  assert.equal(await homeGuard.target(owner, '/portal'), null);
});

test('page guard redirects GET safely but never routes non-GET requests', async t => {
  const f = fixture();
  let writes = 0;
  const base = await server(t, app => {
    app.use((req, _res, next) => { req.session = owner; next(); });
    app.use('/portal', f.guard.page);
    app.all('/portal/register', (_req, res) => { writes++; res.send('mutated'); });
  });
  const get = await fetch(`${base}/portal/register?token=do-not-forward`, { redirect: 'manual', headers: { accept: 'text/html' } });
  assert.equal(get.status, 302);
  assert.equal(get.headers.get('location'), 'https://one.example.test/portal/register');
  f.store.getSettings = async () => { throw new Error('non-GET must not read routing'); };
  const post = await fetch(`${base}/portal/register`, { method: 'POST', headers: { accept: 'application/json' }, body: 'never-replayed' });
  assert.equal(post.status, 200);
  assert.equal(await post.text(), 'mutated');
  const head = await fetch(`${base}/portal/register`, { method: 'HEAD', redirect: 'manual' });
  assert.equal(head.status, 200);
  assert.equal(writes, 2);
});

test('lookup failures and unknown homes never become new allocations', async t => {
  const f = fixture();
  f.homes.set(owner.oid, { userOid: owner.oid, instanceId: '99' });
  await assert.rejects(f.guard.target(owner, '/portal'), /not registered/);
  assert.equal(f.state.inserts, 0);
  f.store.getSettings = async () => { throw new Error('storage is unavailable'); };
  let writes = 0;
  const base = await server(t, app => {
    app.use((req, _res, next) => { req.session = owner; next(); });
    app.use(f.guard.page);
    app.use((_req, res) => { writes++; res.send('bad'); });
  });

  assert.equal((await fetch(base)).status, 503);
  assert.equal(writes, 0);
});

test('invalid default pointing at this site under another ID fails before allocation', async () => {
  const f = fixture();
  f.store.getInstance = async instanceId => ({ instanceId, baseUrl: instances.get('0').baseUrl });
  await assert.rejects(f.guard.target(owner, '/portal'), /same origin/);
  assert.equal(f.state.inserts, 0);
});

test('redirect paths never carry auth credentials or an arbitrary origin', () => {
  for (const p of ['//evil.test/portal', 'https://evil.test/portal', '/portal/../../evil', '/portal/auth/callback?code=secret', '/portal\\evil']) {
    assert.equal(safePortalPath(p), '/portal');
  }
  assert.equal(safePortalPath('/portal/bots/abc?code=secret#token'), '/portal/bots/abc');
});

test('forceRouting=true applies normal sticky routing to admins and bypass users without changing roles', async () => {
  const f = fixture();
  assert.equal(await f.guard.target(admin, '/portal'), null);
  assert.equal(f.state.inserts, 0);
  assert.equal(await f.guard.target(admin, '/portal?forceRouting=true'), 'https://one.example.test/portal?forceRouting=true');
  assert.equal(f.homes.get(admin.oid).instanceId, '1');
  assert.equal(await f.guard.target(admin, '/portal?forceRouting=false'), null);
  f.state.settings.defaultInstanceId = '2';
  assert.equal(await f.guard.target(admin, '/portal?forceRouting=true'), 'https://one.example.test/portal?forceRouting=true');
  f.state.bypass = true;
  assert.equal(await f.guard.target(owner, '/portal'), null);
  assert.equal(await f.guard.target(owner, '/portal?forceRouting=true'), 'https://two.example.test/portal?forceRouting=true');
  const home = createPortalRouting(f.store, { instanceId: '1', publicBaseUrl: 'https://one.example.test' }, () => true);
  assert.equal(await home.target(admin, '/portal?forceRouting=true'), null);
  assert.equal(f.state.inserts, 2);
});

test('forceRouting never overrides global disabled routing and has no aliases', async () => {
  const f = fixture();
  f.state.settings.enabled = false;
  assert.equal(await f.guard.target(admin, '/portal?forceRouting=true'), null);
  assert.equal(f.state.inserts, 0);
  for (const query of ['', '?forceRouting=false', '?forceRouting=1', '?force=1', '?forceRouting=True']) {
    assert.equal(forcesRouting('/portal' + query), false);
  }
  assert.equal(safePortalPath('/portal/register?forceRouting=true&code=private&target=https://evil.test'), '/portal/register?forceRouting=true');
});

test('forceRouting follows an explicit admin destination edit while ordinary admin requests still bypass', async () => {
  const f = fixture();
  f.homes.set(admin.oid, { userOid: admin.oid, instanceId: '0' });
  assert.equal(await f.guard.target(admin, '/portal?forceRouting=true'), null);
  f.homes.set(admin.oid, { userOid: admin.oid, instanceId: '1' });
  assert.equal(await f.guard.target(admin, '/portal'), null);
  assert.equal(await f.guard.target(admin, '/portal?forceRouting=true'), 'https://one.example.test/portal?forceRouting=true');
  assert.equal(f.state.inserts, 0);
});

test('runtime manual-rule resolution receives authenticated identity, not a query email', async () => {
  const f = fixture();
  f.store.resolveUserRoute = async (oid, identity, defaultId) => {
    assert.equal(oid, owner.oid);
    assert.deepEqual(identity, { userUpn: owner.upn, displayName: owner.name });
    assert.equal(defaultId, '1');
    return { userOid: oid, instanceId: '2' };
  };
  assert.equal(await f.guard.target(owner, '/portal?email=somebody@example.test'), 'https://two.example.test/portal');
  assert.equal(f.state.inserts, 0);
});

test('forceRouting survives explicit login and signed OAuth return target without a sticky cookie', async t => {
  const cfg = { tenantId: 'tenant', appRegClientId: 'app', publicBaseUrl: 'https://zero.example.test',
    cookieSecret: 'force-routing-test-only', uamiClientId: '' };
  const base = await server(t, app => {
    const auth = buildAuth(cfg);
    const router = express.Router();
    router.use(rateLimit({ windowMs: 60_000, limit: 1000 }));
    auth.mountAuthRoutes(router);
    router.use(auth.requireSession);
    router.get('/', (_req, res) => res.send('signed in'));
    app.use('/portal', router);
  });
  const login = await fetch(`${base}/portal/auth/login?forceRouting=true`, { redirect: 'manual' });
  assert.equal(login.headers.get('location'), '/portal?forceRouting=true');
  const target = '/portal/register?mode=manual&forceRouting=true';
  const start = await new Promise((resolve, reject) => {
    httpGet(`${base}${target}`, {
      headers: { accept: 'text/html', 'sec-fetch-mode': 'navigate', 'sec-fetch-dest': 'document' },
    }, response => { response.resume(); resolve(response); }).on('error', reject);
  });
  assert.equal(start.statusCode, 302);
  const cookies = start.headers['set-cookie'].join('; ');
  const stateCookie = cookies.match(/=([^;]+)/)[1];
  const stash = JSON.parse(Buffer.from(stateCookie.split('.')[0], 'base64url').toString());
  assert.equal(stash.target, target);
  assert.doesNotMatch(cookies, /forceRouting=/);
});
