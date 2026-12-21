// Copyright (c) Microsoft Corporation.
// Licensed under the MIT License.

import assert from 'node:assert/strict';
import test from 'node:test';
import express from 'express';
import { registerRoutingAdminRoutes } from '../dist/portal/routing-admin.js';
import { RoutingStoreError, RoutingConflictError } from '../dist/portal/routing-store.js';
import { buildAuth } from '../dist/portal/auth.js';

const oid = 'abcdef01-2345-6789-abcd-ef0123456789';
const adminOid = 'abcdef01-2345-6789-abcd-ef0123456700';
const basePath = '/portal/admin/routing';
const identity = { userUpn: 'manual@example.test', displayName: 'Manual User' };
const upnKey = upn => `upn:${encodeURIComponent(upn)}`;
const fixtureOid = index => `12345678-1234-1234-1234-${String(index).padStart(12, '0')}`;
const fixtureRoute = (key, instanceId = '0', extra = {}) => ({
  key, instanceId, source: 'admin', createdAt: '2026-09-01T00:00:00.000Z',
  revision: 'W/"route-1"', ...extra,
});

function storeFixture() {
  const routes = new Map();
  const bypass = new Map();
  const calls = [];
  let nextRevision = 1;
  let settings = { enabled: false, defaultInstanceId: '0', revision: 'r1' };
  const instances = [
    { instanceId: '0', baseUrl: 'https://zero.example.test' },
    { instanceId: '1', baseUrl: 'https://one.example.test' },
  ];
  const store = {
    getSettings: async () => settings,
    getSettingsRevision: async () => settings.revision,
    listInstances: async () => instances,
    getInstance: async id => instances.find(instance => instance.instanceId === id) ?? null,
    getRoute: async id => {
      calls.push(['getRoute', id]);
      return [...routes.values()].find(route => route.userOid === id) ?? null;
    },
    listRouteRules: async () => [...routes.values()],
    getRouteRule: async key => {
      calls.push(['getRouteRule', key]);
      return routes.get(key) ?? [...routes.values()].find(route => upnKey(route.userUpn) === key) ?? null;
    },
    saveRouteRule: async (input, expectedETag) => {
      calls.push(['saveRouteRule', input, expectedETag]);
      const key = input.key ?? input.userOid ?? upnKey(input.userUpn);
      const existing = routes.get(key);
      if (!input.key && [...routes.values()].some(route => route.key === key || route.userUpn === input.userUpn)) {
        throw new RoutingConflictError();
      }
      if (input.key && (!expectedETag || expectedETag !== existing?.revision)) throw new RoutingConflictError();
      if (!instances.some(instance => instance.instanceId === input.instanceId)) {
        throw new RoutingStoreError('Unknown instance.', 'UNKNOWN_INSTANCE', 503);
      }
      const route = fixtureRoute(key, input.instanceId, {
        ...existing, ...input, key, source: 'admin', revision: `W/"saved-${nextRevision++}"`,
      });
      routes.set(key, route);
      return route;
    },
    deleteRouteRule: async (key, expectedETag) => {
      calls.push(['deleteRouteRule', key, expectedETag]);
      if (expectedETag !== routes.get(key)?.revision) throw new RoutingConflictError();
      routes.delete(key);
    },
    listBypassRules: async () => [...bypass.values()],
    addBypassRule: async input => {
      calls.push(['addBypassRule', input]);
      const key = input.userOid ? `bypass:${input.userOid}` : upnKey(input.userUpn);
      if (bypass.has(key)) throw new RoutingConflictError();
      const rule = { ...input, key, revision: `W/"bypass-${nextRevision++}"` };
      bypass.set(key, rule);
      return rule;
    },
    removeBypassRule: async (key, expectedETag) => {
      calls.push(['removeBypassRule', key, expectedETag]);
      if (expectedETag !== undefined && expectedETag !== bypass.get(key)?.revision) throw new RoutingConflictError();
      bypass.delete(key);
    },
    assignRoute: async () => assert.fail('Admin edits must not allocate a login route'),
    deleteRoute: async () => assert.fail('Bypass removal must not delete a route'),
    updateSettings: async (input, revision) => {
      calls.push(['updateSettings', input, revision]);
      if (revision !== settings.revision) throw new RoutingConflictError();
      settings = { ...input, revision: `r${Number(revision.slice(1)) + 1}` };
      return settings;
    },
  };
  return { store, routes, bypass, calls, instances };
}

async function fixture(t) {
  const data = storeFixture();
  const cfg = {
    tenantId: 'tenant', publicBaseUrl: 'http://127.0.0.1', appRegClientId: 'app',
    uamiClientId: '', cookieSecret: 'local-routing-test',
  };
  const auth = buildAuth(cfg);
  const localUsers = [];
  const users = { listAll: () => localUsers };
  const app = express();
  const router = express.Router();
  router.use((req, _res, next) => {
    const actor = req.get('x-test-actor') ?? 'admin';
    if (actor !== 'anonymous') {
      req.session = { oid: actor, name: 'Test operator', upn: 'test@example.test',
        exp: Date.now() + 60_000, authMode: 'browser', csrfToken: 'a'.repeat(43),
        ...(req.get('x-test-cookie') === '1' ? { generation: 'g'.repeat(32) } : {}) };
    }
    next();
  });
  router.use(auth.requireCsrf);
  registerRoutingAdminRoutes(router, {
    store: data.store, users, isAdmin: session => ['admin', adminOid].includes(session.oid), instanceId: '1',
  });
  app.use('/portal', router);
  const server = await new Promise(resolve => {
    const listener = app.listen(0, '127.0.0.1', () => resolve(listener));
  });
  const base = `http://127.0.0.1:${server.address().port}`;
  cfg.publicBaseUrl = base;
  t.after(() => new Promise(resolve => { server.close(resolve); server.closeAllConnections(); }));
  async function get(path = '', headers = {}) {
    return fetch(base + basePath + path, { headers: { accept: 'application/json', ...headers }, redirect: 'manual' });
  }
  async function post(path, body, headers = {}, form = false) {
    return fetch(base + basePath + path, {
      method: 'POST', redirect: 'manual',
      headers: { accept: form ? 'text/html' : 'application/json',
        'content-type': form ? 'application/x-www-form-urlencoded' : 'application/json', ...headers },
      body: form ? new URLSearchParams(body) : JSON.stringify(body),
    });
  }
  return { ...data, localUsers, users, get, post, base };
}

test('all admin endpoints reject nonadmins before reading or writing state', async t => {
  const { get, post, store, users, calls } = await fixture(t);
  for (const name of Object.keys(store)) store[name] = async () => assert.fail(`must not call ${name}`);
  users.listAll = () => assert.fail('must not read users');
  for (const actor of ['user', 'anonymous']) {
    const headers = { 'x-test-actor': actor };
    const expected = actor === 'anonymous' ? 401 : 403;
    for (const path of ['', `/lookup?userOid=${oid}`, `/route?key=${oid}`, '/users', '/instances']) {
      const response = await get(path, headers);
      assert.equal(response.status, expected, path);
      assert.equal((await response.json()).code, 'ADMIN_REQUIRED');
    }
    for (const path of ['/settings', '/route', '/route/delete', '/bypass', '/bypass/remove']) {
      assert.equal((await post(path, identity, headers)).status, expected, path);
    }
  }
  assert.deepEqual(calls, []);
});

test('route deletion is conditional and independent of bypass, settings and local users', async t => {
  const { routes, bypass, post, store, users } = await fixture(t);
  routes.set(oid, fixtureRoute(oid, '1', { userOid: oid, ...identity }));
  bypass.set(`bypass:${oid}`, { key: `bypass:${oid}`, userOid: oid, ...identity, revision: 'b1' });
  const beforeSettings = await store.getSettings();
  users.listAll = () => assert.fail('Deleting a route must not read business user data');
  assert.equal((await post('/route/delete', { key: oid })).status, 400);
  assert.equal((await post('/route/delete', { key: oid, revision: 'stale' })).status, 409);
  assert.equal(routes.size, 1);
  assert.equal((await post('/route/delete', { key: oid, revision: routes.get(oid).revision })).status, 200);
  assert.equal(routes.size, 0);
  assert.equal(bypass.size, 1);
  assert.deepEqual(await store.getSettings(), beforeSettings);
});

test('route deletion retains cookie CSRF protection', async t => {
  const { post, routes } = await fixture(t);
  routes.set(oid, fixtureRoute(oid, '0'));
  const response = await post('/route/delete', { key: oid, revision: routes.get(oid).revision }, { 'x-test-cookie': '1' });
  assert.equal(response.status, 403);
  assert.equal(routes.size, 1);
});

test('disabled and absent settings remain admin-repair accessible without initialization', async t => {
  const { get, store, calls } = await fixture(t);
  const data = await (await get()).json();
  assert.equal(data.instanceId, '1');
  assert.equal(data.settings.enabled, false);
  assert.equal(data.instances.length, 2);
  assert.equal(data.currentUserOid, 'admin');
  assert.deepEqual(data.routes, []);
  assert.deepEqual(data.bypass, []);
  assert.deepEqual(data.pagination, { page: 1, total: 0, totalPages: 1 });
  assert.deepEqual(data.bypassPagination, data.pagination);
  store.getSettings = async () => null;
  assert.equal((await get('', { accept: 'text/html' })).status, 200);
  for (const format of ['format', 'queryformat']) {
    assert.equal((await (await get(`?${format}=json`, { accept: 'text/html' })).json()).settings, null);
  }
  assert.deepEqual(calls, []);
});

test('manual route and bypass are valid without local Users or an OID and coexist independently', async t => {
  const { post, get, users, routes, bypass, calls } = await fixture(t);
  users.listAll = () => assert.fail('Manual rules do not require the local directory');
  const input = { userUpn: ' MANUAL@EXAMPLE.TEST ', displayName: ' Manual User ', instanceId: '1' };
  const routeResponse = await post('/route', input);
  assert.equal(routeResponse.status, 200);
  const route = (await routeResponse.json()).route;
  assert.equal(route.key, upnKey(identity.userUpn));
  assert.equal(route.userOid, undefined);
  assert.equal(route.source, 'admin');
  assert.equal(route.instanceId, '1');
  assert.equal(route.displayName, identity.displayName);
  assert.deepEqual(calls, [
    ['getRouteRule', upnKey(identity.userUpn)],
    ['saveRouteRule', { ...identity, instanceId: '1' }, undefined],
  ]);
  const bypassResponse = await post('/bypass', identity);
  assert.equal(bypassResponse.status, 200);
  const bypassRule = (await bypassResponse.json()).bypass;
  assert.equal(bypassRule.userOid, undefined);
  assert.equal(bypassRule.key, route.key);
  const data = await (await get()).json();
  assert.deepEqual(data.routes.map(rule => rule.key), [route.key]);
  assert.deepEqual(data.bypass, [bypassRule]);
  calls.splice(0);
  assert.equal((await post('/bypass/remove', { key: bypassRule.key, revision: bypassRule.revision })).status, 200);
  assert.deepEqual(calls, [['removeBypassRule', bypassRule.key, bypassRule.revision]]);
  assert.deepEqual(routes.get(route.key), route);
  assert.equal(bypass.size, 0);
});

test('bypass-only removal needs only its key and ETag and never creates a home', async t => {
  const { post, routes, bypass, calls, users } = await fixture(t);
  users.listAll = () => assert.fail('Manual bypass does not need Users');
  const rule = (await (await post('/bypass', identity)).json()).bypass;
  calls.splice(0);
  assert.equal((await post('/bypass/remove', { key: rule.key, revision: rule.revision })).status, 200);
  assert.deepEqual(calls, [['removeBypassRule', rule.key, rule.revision]]);
  assert.equal(routes.size, 0);
  assert.equal(bypass.size, 0);
});

test('selected users normalize identities and allow route and bypass for administrators too', async t => {
  const { post, get, localUsers, calls, routes, bypass } = await fixture(t);
  localUsers.push({ oid: adminOid.toUpperCase(), upn: ' ADMIN@EXAMPLE.TEST ', name: 'Directory Name' });
  const input = { userOid: ` ${adminOid.toUpperCase()} `, userUpn: 'ADMIN@EXAMPLE.TEST', displayName: 'Admin rule' };
  assert.equal((await post('/route', { ...input, instanceId: '0' })).status, 200);
  assert.equal((await post('/bypass', input)).status, 200);
  const normalized = { userOid: adminOid, userUpn: 'admin@example.test', displayName: 'Admin rule' };
  assert.deepEqual(calls, [
    ['getRouteRule', upnKey(normalized.userUpn)],
    ['getRouteRule', adminOid],
    ['saveRouteRule', { ...normalized, instanceId: '0' }, undefined],
    ['addBypassRule', normalized],
  ]);
  assert.equal(routes.has(adminOid), true);
  assert.equal(bypass.has(`bypass:${adminOid}`), true);
  const data = await (await get('', { 'x-test-actor': adminOid })).json();
  assert.equal(data.routes[0].isAdmin, true);
  assert.equal(data.currentUserOid, adminOid);
});

test('editing a bound remote rule changes its destination with the exact expected ETag and preserves bypass', async t => {
  const { post, routes, bypass, calls, localUsers, users } = await fixture(t);
  const original = fixtureRoute(oid, '0', { userOid: oid, ...identity, source: 'auto' });
  routes.set(oid, original);
  const bypassRule = { key: `bypass:${oid}`, userOid: oid, ...identity, revision: 'W/"bypass-1"' };
  bypass.set(bypassRule.key, bypassRule);
  assert.equal(localUsers.length, 0);
  users.listAll = () => assert.fail('An unchanged bound identity does not require Users');
  const input = { key: oid, userOid: oid, ...identity, displayName: 'Edited name', instanceId: '1', revision: original.revision };
  const response = await post('/route', input);
  assert.equal(response.status, 200);
  const saved = (await response.json()).route;
  assert.equal(saved.instanceId, '1');
  assert.equal(saved.source, 'admin');
  assert.equal(saved.displayName, 'Edited name');
  assert.notEqual(saved.revision, original.revision);
  const { revision, ...storeInput } = input;
  assert.deepEqual(calls, [['getRouteRule', oid], ['saveRouteRule', storeInput, revision]]);
  assert.deepEqual(bypass.get(bypassRule.key), bypassRule);
  assert.equal(routes.size, 1);
});

test('duplicate creates return an explicit 409 and existing routes can be fetched by normalized email for editing', async t => {
  const { get, post, routes } = await fixture(t);
  const input = { ...identity, instanceId: '0' };
  const original = (await (await post('/route', input)).json()).route;
  const duplicate = await post('/route', { ...input, instanceId: '1' });
  assert.equal(duplicate.status, 409);
  const duplicateData = await duplicate.json();
  assert.equal(duplicateData.code, 'ROUTE_EXISTS');
  assert.deepEqual(duplicateData.route, original);
  assert.deepEqual(routes.get(original.key), original);
  for (const query of [`key=${encodeURIComponent(original.key)}`, `userUpn=${encodeURIComponent(' MANUAL@EXAMPLE.TEST ')}`]) {
    const response = await get(`/route?${query}`);
    assert.equal(response.status, 200);
    assert.equal(response.headers.get('cache-control'), 'no-store');
    assert.deepEqual(await response.json(), original);
  }
  assert.equal((await post('/route', { ...input, key: original.key, revision: original.revision, instanceId: '1' })).status, 200);
  assert.equal(routes.get(original.key).instanceId, '1');
});

test('duplicate selected-user creates fall back to the canonical OID and never overwrite its route', async t => {
  const { post, routes, localUsers, calls } = await fixture(t);
  localUsers.push({ oid, upn: identity.userUpn, name: identity.displayName });
  const original = fixtureRoute(oid, '0', { userOid: oid });
  routes.set(oid, original);
  const response = await post('/route', { ...identity, userOid: oid, instanceId: '1' });
  assert.equal(response.status, 409);
  const data = await response.json();
  assert.equal(data.code, 'ROUTE_EXISTS');
  assert.deepEqual(data.route, { ...original, ...identity });
  assert.deepEqual(calls, [['getRouteRule', upnKey(identity.userUpn)], ['getRouteRule', oid]]);
  assert.deepEqual(routes.get(oid), original);
});

test('concurrent create winners return Edit existing metadata while unresolved conflicts remain explicit', async t => {
  const { post, routes, store } = await fixture(t);
  const winner = fixtureRoute(upnKey(identity.userUpn), '1', identity);
  store.saveRouteRule = async () => {
    routes.set(winner.key, winner);
    throw new RoutingConflictError();
  };
  const response = await post('/route', { ...identity, instanceId: '0' });
  assert.equal(response.status, 409);
  const data = await response.json();
  assert.equal(data.code, 'ROUTE_EXISTS');
  assert.deepEqual(data.route, winner);
  assert.deepEqual(routes.get(winner.key), winner);
  routes.clear();
  store.saveRouteRule = async () => { throw new RoutingConflictError(); };
  const unresolved = await post('/route', { ...identity, instanceId: '0' });
  assert.equal(unresolved.status, 409);
  const conflict = await unresolved.json();
  assert.equal(conflict.code, 'ROUTING_CONFLICT');
  assert.equal(conflict.route, undefined);
});

test('missing or stale ETags and store conflicts leave routes and bypass unchanged', async t => {
  const { post, routes, bypass, store } = await fixture(t);
  const route = (await (await post('/route', { ...identity, instanceId: '0' })).json()).route;
  const rule = (await (await post('/bypass', identity)).json()).bypass;
  for (const revision of [undefined, 'stale', '*', 123]) {
    const response = await post('/route', { ...identity, key: route.key, instanceId: '1', revision });
    assert.equal(response.status, 409);
    assert.equal((await response.json()).code, 'ROUTING_CONFLICT');
    assert.deepEqual(routes.get(route.key), route);
    assert.deepEqual(bypass.get(rule.key), rule);
  }
  for (const revision of ['stale', '*']) {
    const response = await post('/bypass/remove', { key: rule.key, revision });
    assert.equal(response.status, 409);
    assert.equal((await response.json()).code, 'ROUTING_CONFLICT');
    assert.deepEqual(bypass.get(rule.key), rule);
  }
  for (const method of ['saveRouteRule', 'addBypassRule']) {
    store[method] = async () => { throw new RoutingStoreError('Email belongs to another identity.', 'IDENTITY_CONFLICT', 409); };
  }
  for (const path of ['/route', '/bypass']) {
    const response = await post(path, {
      ...identity, instanceId: '1', ...(path === '/route' ? { key: route.key, revision: route.revision } : {}),
    });
    assert.equal(response.status, 409);
    assert.equal((await response.json()).code, 'IDENTITY_CONFLICT');
  }
  assert.deepEqual(routes.get(route.key), route);
  assert.deepEqual(bypass.get(rule.key), rule);
});

test('selected OIDs must match a unique current local email or the bound edited route', async t => {
  const { post, localUsers, routes, bypass, calls } = await fixture(t);
  const input = { ...identity, userOid: oid, instanceId: '0' };
  for (const records of [
    [],
    [{ oid, upn: 'changed@example.test', name: 'Changed' }],
    [{ oid: fixtureOid(1), upn: identity.userUpn, name: 'Other' }],
    [{ oid, upn: identity.userUpn, name: 'First' }, { oid: fixtureOid(1), upn: ' MANUAL@EXAMPLE.TEST ', name: 'Second' }],
  ]) {
    localUsers.splice(0, localUsers.length, ...records);
    for (const path of ['/route', '/bypass']) {
      const response = await post(path, input);
      assert.equal(response.status, 409);
      assert.equal((await response.json()).code, 'USER_IDENTITY_MISMATCH');
    }
  }
  assert.deepEqual(calls, []);
  assert.equal(routes.size, 0);
  assert.equal(bypass.size, 0);
  routes.set(oid, fixtureRoute(oid, '0', { userOid: oid, ...identity }));
  localUsers.splice(0);
  for (const forged of [{ userOid: fixtureOid(1) }, { userUpn: 'forged@example.test' }]) {
    const response = await post('/route', { ...input, key: oid, revision: routes.get(oid).revision, ...forged });
    assert.equal(response.status, 409);
    assert.equal((await response.json()).code, 'USER_IDENTITY_MISMATCH');
  }
  assert.equal(calls.some(call => call[0] === 'saveRouteRule'), false);
});

test('invalid identities and route targets fail explicitly without mutations', async t => {
  const { post, get, routes, bypass, calls } = await fixture(t);
  for (const [override, code] of [
    [{ userUpn: undefined }, 'INVALID_USER_UPN'], [{ userUpn: 'not-an-email' }, 'INVALID_USER_UPN'],
    [{ userUpn: [] }, 'INVALID_USER_UPN'], [{ userOid: 'bad' }, 'INVALID_USER_OID'],
    [{ displayName: '' }, 'INVALID_INPUT'], [{ displayName: {} }, 'INVALID_INPUT'],
    [{ displayName: 'x'.repeat(201) }, 'INVALID_INPUT'],
  ]) {
    for (const path of ['/route', '/bypass']) {
      const response = await post(path, { ...identity, instanceId: '0', ...override });
      assert.equal(response.status, 400);
      assert.equal((await response.json()).code, code);
    }
  }
  for (const instanceId of [undefined, '', {}, '../bad']) {
    const response = await post('/route', { ...identity, instanceId });
    assert.equal(response.status, 400);
    assert.equal((await response.json()).code, 'INVALID_INSTANCE_ID');
  }
  assert.ok(calls.every(call => call[0] === 'getRouteRule'));
  const missing = await post('/route', { ...identity, instanceId: '0', key: oid, revision: 'old' });
  assert.equal(missing.status, 404);
  assert.equal((await missing.json()).code, 'ROUTE_NOT_FOUND');
  const unknown = await post('/route', { ...identity, instanceId: '999' });
  assert.equal(unknown.status, 503);
  assert.equal((await unknown.json()).code, 'UNKNOWN_INSTANCE');
  for (const query of ['', '?userUpn=bad']) assert.equal((await get(`/route${query}`)).status, 400);
  const absent = await get(`/route?key=${oid}`);
  assert.equal(absent.status, 404);
  assert.equal((await absent.json()).code, 'ROUTE_NOT_FOUND');
  assert.equal(routes.size, 0);
  assert.equal(bypass.size, 0);
});

test('route and bypass datasets filter before independent paging and exclude unassigned local users', async t => {
  const { get, routes, bypass, localUsers, calls } = await fixture(t);
  for (let index = 0; index < 123; index++) {
    const key = fixtureOid(index);
    routes.set(key, fixtureRoute(key, index < 60 ? '0' : '1', {
      userOid: key, userUpn: `person${String(index).padStart(3, '0')}@example.test`, displayName: `Person ${index}`,
    }));
    if (index < 61) bypass.set(`bypass:${key}`, { key: `bypass:${key}`, userOid: key, userUpn: routes.get(key).userUpn, revision: `W/"${index}"` });
  }
  localUsers.push({ oid: fixtureOid(999), upn: 'unassigned@example.test', name: 'Not a rule' });
  const first = await (await get()).json();
  assert.equal(first.routes.length, 50);
  assert.equal(first.bypass.length, 50);
  assert.deepEqual(first.filters, { q: '', instanceId: '' });
  assert.deepEqual(first.pagination, { page: 1, total: 123, totalPages: 3 });
  assert.deepEqual(first.bypassPagination, { page: 1, total: 61, totalPages: 2 });
  const last = await (await get('?page=3&bypassPage=2')).json();
  assert.equal(last.routes.length, 23);
  assert.equal(last.bypass.length, 11);
  const filtered = await (await get('?instanceId=1&page=2&bypassPage=2')).json();
  assert.deepEqual(filtered.pagination, { page: 2, total: 63, totalPages: 2 });
  assert.equal(filtered.routes.length, 13);
  assert.ok(filtered.routes.every(route => route.instanceId === '1'));
  assert.deepEqual(filtered.bypassPagination, last.bypassPagination);
  assert.deepEqual(filtered.bypass, last.bypass);
  for (const query of ['PERSON060@EXAMPLE.TEST', 'Person 60', fixtureOid(60)]) {
    const result = await (await get(`?q=${encodeURIComponent(query)}`)).json();
    assert.equal(result.pagination.total, 1);
    // Bypass stores email and OID, but intentionally has no display name.
    assert.equal(result.bypassPagination.total, query === 'Person 60' ? 0 : 1);
  }
  const independent = await (await get('?q=%20PERSON060%20&instanceId=0')).json();
  assert.deepEqual(independent.filters, { q: 'PERSON060', instanceId: '0' });
  assert.equal(independent.pagination.total, 0);
  assert.equal(independent.bypassPagination.total, 1);
  const unassigned = await (await get('?q=unassigned')).json();
  assert.equal(unassigned.pagination.total, 0);
  assert.equal(unassigned.bypassPagination.total, 0);
  const clamped = await (await get('?page=999&bypassPage=999')).json();
  assert.equal(clamped.pagination.page, 3);
  assert.equal(clamped.bypassPagination.page, 2);
  for (const page of ['0', '-1', 'NaN', '1.5']) {
    const result = await (await get(`?page=${page}&bypassPage=${page}`)).json();
    assert.equal(result.pagination.page, 1);
    assert.equal(result.bypassPagination.page, 1);
  }
  assert.deepEqual(calls, []);
});

test('GET enriches bound rule identities from local Users without persisting changes', async t => {
  const { get, routes, bypass, localUsers, calls } = await fixture(t);
  const route = fixtureRoute(oid, '0', { userOid: oid });
  const rule = { key: `bypass:${oid}`, userOid: oid, revision: 'W/"bypass-1"' };
  routes.set(oid, route);
  bypass.set(rule.key, rule);
  localUsers.push({ oid, upn: 'LOCAL@EXAMPLE.TEST', name: 'Local name' });
  const data = await (await get('?q=local')).json();
  assert.equal(data.routes[0].userUpn, 'local@example.test');
  assert.equal(data.bypass[0].displayName, 'Local name');
  assert.equal((await (await get(`/route?key=${oid}`)).json()).displayName, 'Local name');
  assert.deepEqual(routes.get(oid), route);
  assert.deepEqual(bypass.get(rule.key), rule);
  assert.deepEqual(calls, [['getRouteRule', oid]]);
});

test('user picker searches only current local Users, includes admins, and ignores rule filters', async t => {
  const { get, localUsers, users, routes, bypass, calls } = await fixture(t);
  for (let index = 0; index < 115; index++) {
    localUsers.push({ oid: fixtureOid(index), upn: `local${String(index).padStart(3, '0')}@example.test`, name: `Local ${index}` });
  }
  localUsers[114].oid = adminOid;
  localUsers[114].name = 'Administrator';
  routes.set(oid, fixtureRoute(oid, '1', { userOid: oid, ...identity }));
  bypass.set(`bypass:${oid}`, { key: `bypass:${oid}`, userOid: oid, ...identity, revision: 'W/"1"' });
  const result = await (await get('/users?instanceId=1&page=3')).json();
  assert.equal(result.users.length, 15);
  assert.equal(result.page, 3);
  assert.equal(result.total, 115);
  assert.equal(result.totalPages, 3);
  for (const query of ['ADMINISTRATOR', 'local114@EXAMPLE.test', adminOid]) {
    const filtered = await (await get(`/users?q=${encodeURIComponent(query)}`)).json();
    assert.deepEqual(filtered.users, [{ userOid: adminOid, userUpn: 'local114@example.test', displayName: 'Administrator' }]);
  }
  assert.deepEqual(await (await get('/users?q=manual&page=99')).json(), { users: [], page: 1, total: 0, totalPages: 1 });
  assert.equal((await (await get('/users?page=999')).json()).page, 3);
  users.listAll = () => [{ oid, upn: 'fresh@example.test', name: 'Fresh' }];
  assert.equal((await (await get('/users?q=fresh')).json()).total, 1);
  assert.equal((await (await get('/users?q=local')).json()).total, 0);
  assert.deepEqual(calls, []);
});

test('instance metadata never consults user routes or Users and remains uncached', async t => {
  const { get, users, store } = await fixture(t);
  users.listAll = () => assert.fail('must not read Users');
  store.getRoute = store.listRouteRules = store.listBypassRules = async () => assert.fail('must not read rules');
  const response = await get('/instances');
  assert.equal(response.status, 200);
  assert.equal(response.headers.get('cache-control'), 'no-store');
  const body = await response.json();
  assert.equal(body.currentInstanceId, '1');
  assert.equal(body.defaultInstanceId, '0');
  assert.equal(body.instances.length, 2);
  store.getSettings = async () => null;
  assert.equal((await (await get('/instances')).json()).defaultInstanceId, null);
});

test('settings forms and JSON use optimistic revisions and safe redirects', async t => {
  const { post, get } = await fixture(t);
  const saved = await post('/settings', { enabled: true, defaultInstanceId: '1', revision: 'r1' });
  assert.equal(saved.status, 200);
  assert.equal((await saved.json()).settings.revision, 'r2');
  const stale = await post('/settings', { enabled: false, defaultInstanceId: '0', revision: 'r1' });
  assert.equal(stale.status, 409);
  assert.equal((await stale.json()).code, 'ROUTING_CONFLICT');
  assert.equal((await post('/settings', { enabled: 'yes', defaultInstanceId: '0', revision: 'r2' })).status, 400);
  const form = await post('/settings', { enabled: 'false', defaultInstanceId: '0', revision: 'r2' }, {}, true);
  assert.equal(form.status, 303);
  assert.equal(form.headers.get('location'), `${basePath}?saved=1`);
  assert.equal((await (await get()).json()).settings.enabled, false);
  for (const path of ['/route', '/bypass']) {
    const response = await post(`${path}?forceRouting=true`, { ...identity, instanceId: '1' }, {}, true);
    assert.equal(response.status, 303);
    assert.equal(response.headers.get('location'), `${basePath}?saved=1`);
  }
});

test('malformed configuration repair requires the current ETag and cannot invent one', async t => {
  const { get, post, store, calls } = await fixture(t);
  store.getSettings = async () => { throw new RoutingStoreError('Malformed routing configuration.', 'INVALID_ROUTING_DATA'); };
  const response = await get();
  assert.equal(response.status, 503);
  const data = await response.json();
  assert.equal(data.revision, 'r1');
  assert.equal(data.code, 'INVALID_ROUTING_DATA');
  assert.match(await (await get('', { accept: 'text/html' })).text(), /Disable routing/);
  assert.equal((await post('/settings', { enabled: false, defaultInstanceId: '0' })).status, 400);
  assert.deepEqual(calls, []);
  const stale = await post('/settings', { enabled: false, defaultInstanceId: '0', revision: 'old' });
  assert.equal(stale.status, 409);
  assert.equal(await store.getSettingsRevision(), 'r1');
  assert.equal((await post('/settings', { enabled: false, defaultInstanceId: '0', revision: data.revision })).status, 200);
  store.getSettingsRevision = async () => undefined;
  const missing = await get();
  assert.equal(missing.status, 503);
  assert.equal((await missing.json()).revision, undefined);
  assert.doesNotMatch(await (await get('', { accept: 'text/html' })).text(), /action="\/portal\/admin\/routing\/settings"/);
});

test('storage errors stay explicit and escaped while unexpected failures hide internals', async t => {
  const { get, post, store } = await fixture(t);
  store.getSettings = async () => { throw new RoutingStoreError('<bad setting>', 'BAD_SETTINGS', 503); };
  const json = await get();
  assert.equal(json.status, 503);
  assert.equal((await json.json()).code, 'BAD_SETTINGS');
  const html = await get('', { accept: 'text/html' });
  assert.equal(html.status, 503);
  assert.match(await html.text(), /&lt;bad setting&gt;/);
  store.addBypassRule = async () => { throw Object.assign(new Error('AuthorizationPermissionMismatch'), { statusCode: 403 }); };
  const denied = await post('/bypass', identity);
  assert.equal(denied.status, 403);
  assert.equal((await denied.json()).code, 'ROUTING_OPERATION_FAILED');
  store.addBypassRule = async () => { throw new Error('private backend detail'); };
  const failed = await post('/bypass', identity);
  assert.equal(failed.status, 503);
  assert.doesNotMatch(await failed.text(), /private backend detail/);
  const invalid = await post('/bypass', { ...identity, userOid: '<script>bad</script>' }, {}, true);
  assert.equal(invalid.status, 400);
  assert.doesNotMatch(await invalid.text(), /<script>bad<\/script>/);
});

test('all writes retain cookie CSRF protection', async t => {
  const { post, base, routes, bypass, calls } = await fixture(t);
  const writes = [
    ['/route', { ...identity, instanceId: '0' }],
    ['/bypass', identity],
    ['/bypass/remove', { key: upnKey(identity.userUpn), revision: 'W/"1"' }],
    ['/settings', { enabled: true, defaultInstanceId: '0', revision: 'r1' }],
  ];
  for (const [path, body] of writes) {
    for (const headers of [
      { 'x-test-cookie': '1' },
      { 'x-test-cookie': '1', origin: 'https://foreign.example.test', 'sec-fetch-site': 'cross-site' },
    ]) assert.equal((await post(path, body, headers)).status, 403, path);
  }
  assert.deepEqual(calls, []);
  assert.equal(routes.size, 0);
  assert.equal(bypass.size, 0);
  const headers = { 'x-test-cookie': '1', origin: base, 'sec-fetch-site': 'same-origin', 'x-twin-csrf': 'a'.repeat(43) };
  assert.equal((await post('/route', { ...identity, instanceId: '0' }, headers)).status, 200);
  const added = await post('/bypass', identity, headers);
  assert.equal(added.status, 200);
  const rule = (await added.json()).bypass;
  assert.equal((await post('/bypass/remove', { key: rule.key, revision: rule.revision }, headers)).status, 200);
  assert.equal((await post('/settings', writes[3][1], headers)).status, 200);
});

test('malformed JSON and non-object bodies return 400 without routing mutations', async t => {
  const { base, post, calls } = await fixture(t);
  for (const path of ['/route', '/bypass', '/bypass/remove', '/settings']) {
    const response = await fetch(`${base}${basePath}${path}`, {
      method: 'POST', headers: { accept: 'application/json', 'content-type': 'application/json' }, body: '{bad',
    });
    assert.equal(response.status, 400);
    for (const input of [[], null, 'text']) assert.equal((await post(path, input)).status, 400);
  }
  assert.deepEqual(calls, []);
});

test('old lookup links remain read-only and normalize OIDs without allocating routes', async t => {
  const { get, routes, calls } = await fixture(t);
  const route = fixtureRoute(oid, '0', { userOid: oid, ...identity });
  routes.set(oid, route);
  const response = await get(`/lookup?userOid=${oid.toUpperCase()}`);
  assert.equal(response.status, 200);
  assert.deepEqual((await response.json()).route, route);
  const absent = await get(`/lookup?userOid=${fixtureOid(999)}`);
  assert.equal((await absent.json()).route, null);
  assert.equal((await get('/lookup?userOid=invalid')).status, 400);
  assert.deepEqual(calls, [['getRoute', oid], ['getRoute', fixtureOid(999)]]);
  assert.equal(routes.size, 1);
});
