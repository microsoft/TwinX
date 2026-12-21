// Copyright (c) Microsoft Corporation.
// Licensed under the MIT License.

import assert from 'node:assert/strict';
import test from 'node:test';
import {
  ROUTE_CONFIG_TABLE_NAME, USER_ROUTES_TABLE_NAME, USER_BYPASS_TABLE_NAME,
  RoutingConflictError, RoutingStoreError, TableRoutingStore,
  createRoutingStore, openRoutingStore,
  normalizeRoutingBaseUrl, normalizeRoutingInstanceId, normalizeRoutingUserOid, normalizeRoutingUpn,
} from '../dist/portal/routing-store.js';

const tenant = 'tenant-a';
const oid = 'abcdef01-2345-6789-abcd-ef0123456789';
const otherOid = '12345678-1234-1234-1234-123456789012';
const storageError = (statusCode, code) => Object.assign(new Error(code), { statusCode, code });

class Table {
  rows = new Map();
  calls = [];
  version = 0;
  beforeTransaction;
  seed(row) {
    const entity = { partitionKey: tenant, ...row, etag: `W/"${++this.version}"` };
    this.rows.set(`${entity.partitionKey}/${entity.rowKey}`, entity);
    return entity;
  }
  async getEntity(pk, rk) {
    this.calls.push(['get', pk, rk]);
    const entity = this.rows.get(`${pk}/${rk}`);
    if (!entity) throw storageError(404, 'ResourceNotFound');
    return { ...entity };
  }
  async *listEntities(options) {
    this.calls.push(['list', options]);
    const filter = options.queryOptions.filter;
    assert.ok(filter.includes(`PartitionKey eq '${tenant}'`));
    const prefix = filter.includes("'instance:'") ? 'instance:' : filter.includes("'bypass:'") ? 'bypass:' : '';
    for (const entity of this.rows.values()) {
      if (entity.partitionKey === tenant && entity.rowKey.startsWith(prefix)) yield { ...entity };
    }
  }
  async createEntity(entity) {
    this.calls.push(['create', entity]);
    if (this.rows.has(`${entity.partitionKey}/${entity.rowKey}`)) throw storageError(409, 'EntityAlreadyExists');
    return this.seed(entity);
  }
  async updateEntity(entity, mode, options) {
    this.calls.push(['update', entity, mode, options]);
    const old = this.rows.get(`${entity.partitionKey}/${entity.rowKey}`);
    if (!old) throw storageError(404, 'ResourceNotFound');
    if (old.etag !== options.etag) throw storageError(412, 'UpdateConditionNotSatisfied');
    return this.seed(mode === 'Replace' ? entity : { ...old, ...entity });
  }
  async deleteEntity(pk, rk) {
    this.calls.push(['delete', pk, rk]);
    if (!this.rows.delete(`${pk}/${rk}`)) throw storageError(404, 'ResourceNotFound');
  }
  async submitTransaction(actions) {
    await this.beforeTransaction?.(actions);
    const draft = new Map(this.rows);
    for (const [verb, entity, mode, options] of actions) {
      assert.equal(entity.partitionKey, tenant);
      const key = `${entity.partitionKey}/${entity.rowKey}`;
      const old = draft.get(key);
      if (verb === 'create' && old) throw storageError(409, 'EntityAlreadyExists');
      if (verb === 'update' && (!old || old.etag !== options.etag)) throw storageError(412, 'UpdateConditionNotSatisfied');
      draft.set(key, { ...(mode === 'Merge' ? old : {}), ...entity, etag: `W/"${++this.version}"` });
    }
    this.calls.push(['transaction', actions]);
    this.rows = draft;
    return { subResponses: actions.map(() => ({ status: 204 })) };
  }
}

function fixture({ enabled = true, defaultInstanceId = '0' } = {}) {
  const routes = new Table();
  const config = new Table();
  const bypass = new Table();
  config.seed({ rowKey: 'settings', enabled, defaultInstanceId });
  config.seed({ rowKey: 'instance:0', instanceId: '0', baseUrl: 'https://zero.example.test' });
  config.seed({ rowKey: 'instance:1', instanceId: '1', baseUrl: 'https://one.example.test/' });
  const store = new TableRoutingStore(tenant, routes, config, bypass);
  return { store, routes, config, bypass };
}

test('normalizers enforce canonical IDs, normalized OIDs, and trusted HTTPS origins', () => {
  for (const id of ['0', '1', '9007199254740993000']) assert.equal(normalizeRoutingInstanceId(id), id);
  for (const id of ['', '00', '01', '-1', '1.0', '+1', ' 1', '1 ', '1e2', 0, null]) {
    assert.throws(() => normalizeRoutingInstanceId(id), RoutingStoreError);
  }
  assert.equal(normalizeRoutingUserOid(` ${oid.toUpperCase()} `), oid);
  for (const value of ['', 'not-an-oid', oid + '/', null]) {
    assert.throws(() => normalizeRoutingUserOid(value), RoutingStoreError);
  }
  assert.equal(normalizeRoutingBaseUrl('https://ONE.example.test:443/'), 'https://one.example.test');
  for (const value of [
    'http://one.example.test', '//one.example.test', 'https://user:pass@one.example.test',
    'https://@one.example.test',
    'https://one.example.test/path', 'https://one.example.test/../', 'https://one.example.test/?',
    'https://one.example.test/#', 'https://one.example.test?x=y', 'https://one.example.test\\',
    ' https://one.example.test', 'https://one.example.test\n', null,
  ]) assert.throws(() => normalizeRoutingBaseUrl(value), RoutingStoreError);
});

test('disabled and uninitialized routing never touch user mappings or bypass', async () => {
  const { store, config, routes } = fixture({ enabled: false });
  assert.deepEqual(await store.decide('invalid-oid', '', 'http://local'), { kind: 'disabled' });
  assert.deepEqual(routes.calls, []);
  assert.deepEqual(config.calls.map(call => call[2]), ['settings']);
  config.rows.clear();
  assert.equal(await store.getSettings(), null);
  assert.deepEqual(await store.resolve(oid), { kind: 'disabled' });
  assert.deepEqual(await store.listInstances(), []);
  assert.deepEqual(await store.listBypass(), []);
  assert.deepEqual(routes.calls, []);
});

test('only explicit Azure missing errors mean uninitialized; auth/network/parse failures propagate', async () => {
  for (const error of [
    storageError(403, 'AuthorizationPermissionMismatch'),
    storageError(404, 'UnexpectedProxy404'),
    new SyntaxError('bad response JSON'), new Error('network unavailable'),
  ]) {
    const { store, config, routes } = fixture();
    config.getEntity = async () => { throw error; };
    await assert.rejects(store.resolve(oid), err => err === error);
    assert.deepEqual(routes.calls, []);
  }
  const { store, config } = fixture();
  config.getEntity = async () => { throw storageError(404, 'TableNotFound'); };
  config.listEntities = async function* () { throw storageError(404, 'TableNotFound'); };
  assert.equal(await store.getSettings(), null);
  assert.deepEqual(await store.listInstances(), []);
  assert.deepEqual(await store.listBypass(), []);
  const denied = storageError(403, 'AuthorizationPermissionMismatch');
  config.listEntities = async function* () { throw denied; };
  await assert.rejects(store.listInstances(), err => err === denied);
});

test('bypass precedes mapping reads/allocation and needs no preassigned home', async () => {
  const { store, routes } = fixture();
  await store.addBypass(` ${oid.toUpperCase()} `);
  await store.addBypass(oid);
  assert.deepEqual(await store.listBypass(), [oid]);
  assert.equal(await store.isBypassed(otherOid), false);
  assert.deepEqual(await store.decide(oid, '', 'http://local'), { kind: 'bypass' });
  assert.deepEqual(routes.calls, []);
  await store.removeBypass(oid);
  assert.equal(await store.isBypassed(oid), false);
  await store.assignRoute(oid, '1', 'admin');
  await store.removeBypass(oid);
  await store.removeBypass(oid);
  assert.equal(await store.isBypassed(oid), false);
  assert.equal((await store.getRoute(oid)).instanceId, '1');
});

test('allocation is sticky across default changes and independently opened stores', async () => {
  const { store, config, routes } = fixture();
  const first = await store.decide(oid, '0', 'https://zero.example.test/');
  assert.equal(first.kind, 'local');
  assert.equal(first.route.source, 'auto');
  assert.equal(first.route.userOid, oid);
  assert.equal(new Date(first.route.createdAt).toISOString(), first.route.createdAt);
  const reopened = new TableRoutingStore(tenant, routes, config, store.bypass);
  const settings = await store.getSettings();
  await store.updateSettings({ enabled: true, defaultInstanceId: '1' }, settings.revision);
  assert.equal((await reopened.getSettings()).defaultInstanceId, '1');
  assert.deepEqual((await reopened.resolve(oid)).route, first.route);
  const next = await reopened.decide(otherOid, '0', 'https://zero.example.test');
  assert.equal(next.kind, 'redirect');
  assert.equal(next.target.baseUrl, 'https://one.example.test');
  assert.equal(next.route.instanceId, '1');
  assert.deepEqual(await reopened.assignRoute(oid, '1', 'admin'), first.route);
  assert.equal(routes.calls.filter(call => call[0] === 'create').length, 2);
});

test('concurrent insert-if-absent allocations return the persisted winner', async () => {
  const { store, routes, config } = fixture();
  const second = new TableRoutingStore(tenant, routes, config, store.bypass);
  const [first, next] = await Promise.all([
    store.assignRoute(oid, '0', 'init'), second.assignRoute(oid, '1', 'admin'),
  ]);
  assert.deepEqual(first, next);
  assert.deepEqual(await store.getRoute(oid), first);
  assert.equal(routes.calls.filter(call => call[0] === 'create').length, 2);
  assert.equal(routes.rows.size, 1);
  assert.equal(routes.calls.some(call => ['update', 'delete'].includes(call[0])), false);
});

test('concurrent create conflicts do not become phantom successful assignments', async () => {
  const { store, routes } = fixture();
  routes.createEntity = async () => { throw storageError(409, 'EntityAlreadyExists'); };
  await assert.rejects(store.assignRoute(oid, '0', 'auto'), { code: 'MISSING_ROUTE_WINNER' });
  const unrelated = storageError(409, 'TableBeingDeleted');
  routes.createEntity = async () => { throw unrelated; };
  await assert.rejects(store.assignRoute(oid, '0', 'auto'), err => err === unrelated);
});

test('unknown default and mapped instances fail closed, never reallocate', async () => {
  const { store, routes, config } = fixture({ defaultInstanceId: '9' });
  await assert.rejects(store.resolve(oid), { code: 'UNKNOWN_INSTANCE' });
  assert.equal(routes.calls.some(call => call[0] === 'create'), false);
  await store.assignRoute(oid, '1', 'init');
  config.rows.delete(`${tenant}/instance:1`);
  await assert.rejects(store.resolve(oid), { code: 'UNKNOWN_INSTANCE' });
  assert.equal((await store.getRoute(oid)).instanceId, '1');
  assert.equal(routes.calls.filter(call => call[0] === 'create').length, 1);
});

test('local logical IDs and origins must agree; redirect-to-self is rejected', async () => {
  const { store } = fixture();
  await store.assignRoute(oid, '0', 'init');
  await assert.rejects(store.decide(oid, '0', 'https://wrong.example.test'), { code: 'INSTANCE_URL_MISMATCH' });
  await assert.rejects(store.decide(oid, '1', 'https://zero.example.test'), { code: 'INSTANCE_URL_MISMATCH' });
  assert.equal((await store.decide(oid, '1', 'https://one.example.test')).kind, 'redirect');
});

test('settings use ETag compare-and-swap, reject wildcard and validate enabled defaults', async () => {
  const { store, config } = fixture();
  const old = await store.getSettings();
  const next = await store.updateSettings({ enabled: true, defaultInstanceId: '1' }, old.revision);
  assert.notEqual(next.revision, old.revision);
  assert.deepEqual(await store.getSettings(), next);
  const update = config.calls.find(call => call[0] === 'update');
  assert.equal(update[2], 'Merge');
  assert.equal(update[3].etag, old.revision);
  await assert.rejects(store.updateSettings({ enabled: false, defaultInstanceId: '0' }, old.revision),
    err => err instanceof RoutingConflictError && err.statusCode === 409);
  for (const bad of ['', '*', undefined]) {
    await assert.rejects(store.updateSettings({ enabled: false, defaultInstanceId: '0' }, bad), RoutingConflictError);
  }
  await assert.rejects(store.updateSettings({ enabled: true, defaultInstanceId: '9' }, next.revision), { code: 'UNKNOWN_INSTANCE' });
  await assert.rejects(store.updateSettings({ enabled: 'true', defaultInstanceId: '0' }, next.revision), { code: 'INVALID_SETTINGS' });
  const disabled = await store.updateSettings({ enabled: false, defaultInstanceId: '9' }, next.revision);
  assert.equal(disabled.enabled, false);
  assert.equal(disabled.defaultInstanceId, '9');
});

test('settings updates do not initialize missing configuration or mask write failures', async () => {
  const { store, config } = fixture();
  config.rows.delete(`${tenant}/settings`);
  await assert.rejects(store.updateSettings({ enabled: false, defaultInstanceId: '0' }, 'old'),
    { statusCode: 404 });
  assert.equal(config.calls.some(call => call[0] === 'create'), false);
  const denied = storageError(403, 'AuthorizationPermissionMismatch');
  config.updateEntity = async () => { throw denied; };
  await assert.rejects(store.updateSettings({ enabled: false, defaultInstanceId: '0' }, 'old'), err => err === denied);
});

test('malformed settings, catalogs, bypasses and mappings throw instead of being treated as absent', async () => {
  for (const patch of [{ enabled: 'true' }, { defaultInstanceId: '00' }, { etag: '' }]) {
    const { store, config } = fixture();
    Object.assign(config.rows.get(`${tenant}/settings`), patch);
    await assert.rejects(store.getSettings(), RoutingStoreError);
  }
  const { store, config, routes } = fixture();
  config.rows.get(`${tenant}/instance:0`).baseUrl = 'https://zero.example.test/untrusted';
  await assert.rejects(store.listInstances(), RoutingStoreError);
  await assert.rejects(store.resolve(oid), RoutingStoreError);
  assert.equal(routes.rows.size, 0);
  config.seed({ rowKey: `bypass:${oid}`, userOid: otherOid });
  await assert.rejects(store.isBypassed(oid), { code: 'INVALID_ROUTING_DATA' });
  await assert.rejects(store.listBypass(), { code: 'INVALID_ROUTING_DATA' });
  for (const patch of [{ source: 'bad' }, { createdAt: 123 }, { instanceId: 0 }]) {
    routes.seed({ rowKey: oid, instanceId: '0', createdAt: '2026-09-01T00:00:00.000Z', source: 'init', ...patch });
    await assert.rejects(store.getRoute(oid), RoutingStoreError);
  }
});

test('queries and writes stay tenant-scoped; bypass and catalog listing use disjoint ranges', async () => {
  const { store, config, routes } = fixture();
  config.seed({ partitionKey: 'other-tenant', rowKey: 'instance:9', instanceId: '9', baseUrl: 'https://other.example.test' });
  assert.deepEqual((await store.listInstances()).map(instance => instance.instanceId), ['0', '1']);
  await store.addBypass(oid);
  assert.deepEqual(await store.listBypass(), [oid]);
  await store.assignRoute(oid, '0', 'init');
  assert.equal(routes.rows.values().next().value.partitionKey, tenant);
  const filters = config.calls.filter(call => call[0] === 'list').map(call => call[1].queryOptions.filter);
  assert.ok(filters[0].includes("RowKey lt 'instance;'"));
  assert.ok(filters[1].includes("RowKey lt 'bypass;'"));
});

test('factory is synchronous, uses unsuffixed tables, and local mode is disabled without writes', async () => {
  const saved = { backend: process.env.TWIN_REGISTRY_BACKEND, endpoint: process.env.TWIN_TABLE_ENDPOINT };
  try {
    delete process.env.TWIN_REGISTRY_BACKEND;
    delete process.env.TWIN_TABLE_ENDPOINT;
    const local = createRoutingStore({ tenantId: tenant });
    assert.equal(local instanceof Promise, false);
    assert.equal(await local.getSettings(), null);
    assert.deepEqual(await local.decide(oid, '0', 'http://localhost'), { kind: 'disabled' });
    await assert.rejects(local.addBypass(oid), { code: 'ROUTING_UNSUPPORTED' });
    await assert.rejects(local.assignRoute(oid, '0', 'admin'), { code: 'ROUTING_UNSUPPORTED' });
    await assert.rejects(local.deleteRouteRule(oid), { code: 'ROUTING_UNSUPPORTED' });
    process.env.TWIN_REGISTRY_BACKEND = 'table';
    assert.throws(() => openRoutingStore({ tenantId: tenant }), { code: 'MISSING_TABLE_ENDPOINT' });
    const table = openRoutingStore({ tenantId: tenant, endpoint: 'https://example.table.core.windows.net' });
    assert.ok(table instanceof TableRoutingStore);
    assert.equal(table.routes.tableName, USER_ROUTES_TABLE_NAME);
    assert.equal(table.config.tableName, ROUTE_CONFIG_TABLE_NAME);
    assert.equal(table.bypass.tableName, USER_BYPASS_TABLE_NAME);
    assert.equal(USER_BYPASS_TABLE_NAME, 'userbypass');
    assert.equal(USER_ROUTES_TABLE_NAME, 'userroutes');
    assert.equal(ROUTE_CONFIG_TABLE_NAME, 'routeconfig');
    process.env.TWIN_REGISTRY_BACKEND = 'TABLE';
    assert.ok(openRoutingStore({ tenantId: tenant, endpoint: 'https://example.table.core.windows.net' }) instanceof TableRoutingStore);
  } finally {
    for (const [key, value] of [['TWIN_REGISTRY_BACKEND', saved.backend], ['TWIN_TABLE_ENDPOINT', saved.endpoint]]) {
      if (value === undefined) delete process.env[key];
      else process.env[key] = value;
    }
  }
});

test('conditional settings updates normalize Azure 412 even without a service error code', async () => {
  const { store, config } = fixture();
  config.updateEntity = async () => { throw Object.assign(new Error('Precondition failed'), { statusCode: 412 }); };
  await assert.rejects(store.updateSettings({ enabled: false, defaultInstanceId: '0' }, 'current-etag'), RoutingConflictError);
});

test('live Azure OData error envelopes preserve missing and conflicting entity semantics', async () => {
  const { store, config, routes } = fixture();
  const odataError = (statusCode, code) => Object.assign(new Error('Azure Table response'), {
    statusCode, details: { odataError: { code } },
  });
  config.getEntity = async () => { throw odataError(404, 'ResourceNotFound'); };
  assert.equal(await store.isBypassed(oid), false);
  assert.equal(await store.getSettings(), null);
  const original = routes.getEntity.bind(routes);
  routes.getEntity = async (...args) => {
    try { return await original(...args); }
    catch { throw odataError(404, 'ResourceNotFound'); }
  };
  assert.equal(await store.getRoute(oid), null);
  const concurrent = fixture();
  concurrent.routes.createEntity = async entity => {
    concurrent.routes.seed({ ...entity, instanceId: '1', source: 'admin' });
    throw odataError(409, 'EntityAlreadyExists');
  };
  assert.equal((await concurrent.store.assignRoute(oid, '0', 'auto')).instanceId, '1');
});

test('UPNs normalize safely, reject unknown/wildcards, and encode guest aliases', async () => {
  assert.equal(normalizeRoutingUpn(' Guest_Example.com#EXT#@Tenant.test '), 'guest_example.com#ext#@tenant.test');
  for (const value of ['', 'unknown', '*@example.test', 'user?@example.test', 'a@@b', 'a@b\nc', null, 12]) {
    assert.throws(() => normalizeRoutingUpn(value), { code: 'INVALID_USER_UPN' });
  }
  const { store, routes } = fixture();
  const userUpn = 'guest_example.com#ext#@tenant.test';
  const route = await store.assignRoute(oid, '0', 'init', { userUpn: ` ${userUpn.toUpperCase()} `, displayName: ' Guest ' });
  assert.equal(route.userUpn, userUpn);
  assert.equal(route.displayName, 'Guest');
  const alias = routes.rows.get(`${tenant}/upn:${encodeURIComponent(userUpn)}`);
  assert.equal(alias.userOid, oid);
  assert.equal(alias.instanceId, undefined);
  assert.deepEqual(await store.getRouteByUpn(userUpn.toUpperCase()), route);
  assert.deepEqual(await store.listRoutes(), [route]);
});

test('legacy OID home and bypass gain trusted names; rename keeps both aliases and the original home', async () => {
  const { store, routes, config } = fixture();
  const original = await store.assignRoute(oid, '0', 'init');
  await store.addBypass(oid);
  await store.rememberIdentity(oid, { userUpn: 'old@example.test', displayName: 'Old Name' });
  await store.rememberIdentity(oid, { userUpn: 'new@example.test', displayName: 'New Name' });
  const home = await store.assignRoute(oid, '1', 'admin', { userUpn: 'new@example.test' });
  assert.deepEqual(home, { ...original, revision: home.revision, userUpn: 'new@example.test', displayName: 'New Name' });
  assert.deepEqual(await store.getRouteByUpn('old@example.test'), home);
  assert.deepEqual(await store.getRouteByUpn('new@example.test'), home);
  assert.deepEqual(await store.listBypassUsers(), [{ userOid: oid, userUpn: 'new@example.test', displayName: 'New Name' }]);
  for (const upn of ['old@example.test', 'new@example.test']) {
    await assert.rejects(store.assignRoute(otherOid, '1', 'admin', { userUpn: upn }), { code: 'IDENTITY_CONFLICT' });
    await assert.rejects(store.addBypass(otherOid, { userUpn: upn }), { code: 'IDENTITY_CONFLICT' });
  }
  assert.equal(await store.getRoute(otherOid), null);
  assert.equal(await store.isBypassed(otherOid), false);
  assert.ok(routes.calls.filter(call => call[0] === 'update').every(call =>
    !('instanceId' in call[1]) && !('source' in call[1]) && !('createdAt' in call[1]) && call[3].etag !== '*'));
  assert.equal([...routes.calls, ...config.calls].some(call => call[0] === 'delete'), false);
});

test('rememberIdentity and named bypass never allocate a home; OID-only fallback remains readable as unknown', async () => {
  const { store, routes } = fixture();
  await store.rememberIdentity(oid, { userUpn: 'known@example.test' });
  assert.equal(await store.getRoute(oid), null);
  assert.equal(await store.getRouteByUpn('known@example.test'), null);
  assert.deepEqual(await store.listRoutes(), []);
  await store.addBypass(oid, { userUpn: 'known@example.test', displayName: 'Known' });
  assert.deepEqual(await store.listBypassUsers(), [{ userOid: oid, userUpn: 'known@example.test', displayName: 'Known' }]);
  assert.equal(routes.rows.size, 1);
  const fallback = await store.assignRoute(otherOid, '1', 'admin');
  assert.equal(fallback.userUpn, undefined);
  assert.deepEqual(await store.listRoutes(), [fallback]);
});

test('concurrent UPN claims cannot bind two OIDs, including claims from independently opened stores', async () => {
  const { store, routes, config } = fixture();
  const second = new TableRoutingStore(tenant, routes, config, store.bypass);
  const results = await Promise.allSettled([
    store.assignRoute(oid, '0', 'auto', { userUpn: 'shared@example.test' }),
    second.assignRoute(otherOid, '1', 'auto', { userUpn: 'shared@example.test' }),
  ]);
  assert.equal(results.filter(result => result.status === 'fulfilled').length, 1);
  const failed = results.find(result => result.status === 'rejected');
  assert.equal(failed.reason.code, 'IDENTITY_CONFLICT');
  const winner = results.find(result => result.status === 'fulfilled').value;
  assert.deepEqual(await second.getRouteByUpn('shared@example.test'), winner);
  assert.deepEqual(await store.listRoutes(), [winner]);
});

test('same OID concurrent renamed identities still create exactly one canonical home', async () => {
  const { store, routes, config } = fixture();
  const second = new TableRoutingStore(tenant, routes, config, store.bypass);
  const results = await Promise.allSettled([
    store.assignRoute(oid, '0', 'init', { userUpn: 'old@example.test' }),
    second.assignRoute(oid, '1', 'auto', { userUpn: 'new@example.test' }),
  ]);
  assert.ok(results.some(result => result.status === 'fulfilled'));
  const homes = await store.listRoutes();
  assert.equal(homes.length, 1);
  for (const upn of ['old@example.test', 'new@example.test']) {
    assert.deepEqual(await store.getRouteByUpn(upn), homes[0]);
  }
  assert.equal(routes.rows.size, 3);
});

test('alias corruption and conditional metadata failures fail explicitly without changing a home', async () => {
  const { store, routes } = fixture();
  const original = await store.assignRoute(oid, '0', 'init');
  routes.updateEntity = async () => { throw storageError(412, 'UpdateConditionNotSatisfied'); };
  await assert.rejects(store.rememberIdentity(oid, { userUpn: 'known@example.test' }), { code: 'IDENTITY_UPDATE_CONFLICT' });
  assert.deepEqual(await store.getRoute(oid), original);
  routes.seed({ rowKey: 'upn:wrong%40example.test', userOid: oid, userUpn: 'different@example.test' });
  await assert.rejects(store.getRouteByUpn('wrong@example.test'), { code: 'INVALID_ROUTING_DATA' });
  routes.seed({ rowKey: 'upn:wrong%40example.test', userOid: oid, userUpn: 'wrong@example.test', instanceId: '1' });
  await assert.rejects(store.getRouteByUpn('wrong@example.test'), { code: 'INVALID_ROUTING_DATA' });
  routes.seed({ rowKey: oid, ...original, userOid: otherOid });
  await assert.rejects(store.getRouteByUpn('known@example.test'), { code: 'INVALID_ROUTING_DATA' });
});

test('route listing consumes every asynchronous page and propagates storage failures', async () => {
  const { store, routes } = fixture();
  await store.assignRoute(oid, '0', 'init');
  await store.assignRoute(otherOid, '1', 'admin', { userUpn: 'second@example.test' });
  const entities = [...routes.rows.values()];
  routes.listEntities = async function* () {
    for (const entity of entities) { await Promise.resolve(); yield entity; }
  };
  assert.equal((await store.listRoutes()).length, 2);
  routes.listEntities = async function* () { throw storageError(403, 'AuthorizationPermissionMismatch'); };
  await assert.rejects(store.listRoutes(), { statusCode: 403 });
});

const identity = { userUpn: 'manual@example.test', displayName: 'Manual User' };
const routeInput = { ...identity, instanceId: '1' };

test('manual rules need no OID or Users row and bind atomically before the default', async () => {
  const { store, routes } = fixture();
  const rule = await store.saveRouteRule(routeInput);
  assert.equal(rule.key, 'upn:manual%40example.test');
  assert.equal(rule.userOid, undefined);
  assert.equal(await store.getRoute(oid), null);
  assert.deepEqual(await store.listRouteRules(), [rule]);
  await assert.rejects(store.saveRouteRule(routeInput), RoutingConflictError);
  const home = await store.resolveUserRoute(oid, identity, '0');
  assert.equal(home.instanceId, '1');
  assert.equal(home.source, 'admin');
  assert.equal(home.createdAt, rule.createdAt);
  assert.equal(home.userOid, oid);
  const alias = routes.rows.get(`${tenant}/${rule.key}`);
  assert.equal(alias.userOid, oid);
  assert.equal(alias.instanceId, undefined);
  assert.equal((await store.getRouteRule(rule.key)).key, oid);
  assert.equal((await store.listRouteRules()).length, 1);
  const actions = routes.calls.filter(call => call[0] === 'transaction').at(-1)[1];
  assert.equal(actions.length, 2);
  assert.equal(actions[0][2], 'Replace');
  assert.equal(actions[0][3].etag, rule.revision);
  await assert.rejects(store.resolveUserRoute(otherOid, identity, '0'), { code: 'IDENTITY_CONFLICT' });
});

test('admin destination edits use ETags and auto-assignment cannot undo an edit', async () => {
  const { store } = fixture();
  const first = await store.saveRouteRule(routeInput);
  const changed = await store.saveRouteRule({ ...routeInput, key: first.key, instanceId: '0' }, first.revision);
  await assert.rejects(store.saveRouteRule({ ...routeInput, key: first.key }, first.revision), RoutingConflictError);
  assert.equal((await store.resolveUserRoute(oid, identity, '1')).instanceId, '0');
  const bound = await store.getRouteRule(oid);
  const edited = await store.saveRouteRule({ ...routeInput, key: bound.key }, bound.revision);
  assert.equal(edited.instanceId, '1');
  assert.equal(edited.createdAt, changed.createdAt);
  assert.equal((await store.assignRoute(oid, '0', 'auto')).instanceId, '1');
  assert.equal((await store.resolveUserRoute(oid, identity, '0')).instanceId, '1');
});

test('manual create winning a default race is never lost', async () => {
  const { store, routes } = fixture();
  routes.beforeTransaction = async actions => {
    if (!actions.some(([verb, entity]) => verb === 'create' && entity.rowKey === oid)) return;
    routes.beforeTransaction = undefined;
    await store.saveRouteRule(routeInput);
  };
  assert.equal((await store.resolveUserRoute(oid, identity, '0')).instanceId, '1');
  assert.equal((await store.listRouteRules()).length, 1);
});

test('default winning a manual create race makes create conflict rather than silently succeed', async () => {
  const { store, routes } = fixture();
  routes.beforeTransaction = async () => {
    routes.beforeTransaction = undefined;
    await store.resolveUserRoute(oid, identity, '0');
  };
  await assert.rejects(store.saveRouteRule(routeInput), RoutingConflictError);
  assert.equal((await store.getRoute(oid)).instanceId, '0');
});

test('admin edit winning first-login binding is reread, not overwritten by stale pending data', async () => {
  const { store, routes } = fixture();
  const rule = await store.saveRouteRule(routeInput);
  routes.beforeTransaction = async () => {
    routes.beforeTransaction = undefined;
    await store.saveRouteRule({ ...routeInput, key: rule.key, instanceId: '0' }, rule.revision);
  };
  assert.equal((await store.resolveUserRoute(oid, identity, '1')).instanceId, '0');
  assert.equal((await store.getRouteRule(oid)).source, 'admin');
});

test('first-login binding winning an admin edit makes the stale edit conflict', async () => {
  const { store, routes } = fixture();
  const rule = await store.saveRouteRule(routeInput);
  routes.beforeTransaction = async () => {
    routes.beforeTransaction = undefined;
    await store.resolveUserRoute(oid, identity, '0');
  };
  await assert.rejects(store.saveRouteRule({ ...routeInput, key: rule.key, instanceId: '0' }, rule.revision), RoutingConflictError);
  assert.equal((await store.getRoute(oid)).instanceId, '1');
  assert.equal(routes.rows.get(`${tenant}/${rule.key}`).instanceId, undefined);
});

test('pending manual destination supersedes legacy OID home only on verified login', async () => {
  const { store } = fixture();
  const legacy = await store.assignRoute(oid, '0', 'init');
  const rule = await store.saveRouteRule(routeInput);
  assert.equal(rule.userOid, undefined);
  assert.deepEqual(await store.getRoute(oid), legacy);
  const home = await store.resolveUserRoute(oid, identity, '0');
  assert.equal(home.instanceId, '1');
  assert.equal(home.createdAt, legacy.createdAt);
});

test('known OID input must match aliases and stored identity; admin email alone stays unbound', async () => {
  const { store } = fixture();
  await store.resolveUserRoute(oid, { userUpn: 'known@example.test' }, '0');
  await assert.rejects(store.saveRouteRule({ ...routeInput, userOid: oid }, (await store.getRouteRule(oid)).revision), { code: 'IDENTITY_CONFLICT' });
  await assert.rejects(store.addBypassRule({ ...identity, userOid: oid }), { code: 'IDENTITY_CONFLICT' });
  await assert.rejects(store.saveRouteRule({ ...routeInput, userOid: otherOid, userUpn: 'known@example.test' }), { code: 'IDENTITY_CONFLICT' });
  const manual = await store.saveRouteRule(routeInput);
  assert.equal(manual.userOid, undefined);
  assert.equal((await store.getRoute(oid)).instanceId, '0');
});

test('route and bypass coexist, and bypass add/bind/remove never changes the destination', async () => {
  const { store, routes, config } = fixture();
  const home = await store.resolveUserRoute(oid, identity, '1');
  const bypass = await store.addBypassRule(identity);
  assert.equal(bypass.userOid, oid);
  assert.equal(await store.isBypassed(oid, identity), true);
  await assert.rejects(store.addBypassRule(identity), RoutingConflictError);
  await assert.rejects(store.removeBypassRule(bypass.key, 'stale'), RoutingConflictError);
  await store.removeBypassRule(bypass.key, (await store.listBypassRules())[0].revision);
  assert.equal(await store.isBypassed(oid, identity), false);
  assert.deepEqual(await store.getRoute(oid), home);
  assert.equal(routes.rows.size, 2);
  assert.equal(config.calls.some(call => ['create', 'update', 'transaction'].includes(call[0])), false);
});

test('manual bypass works without a route, binds only verified OID, and removal needs no home', async () => {
  const { store, bypass } = fixture();
  const rule = await store.addBypassRule(identity);
  assert.equal(rule.userOid, undefined);
  assert.equal(await store.isBypassed(oid), false);
  assert.equal(await store.isBypassed(oid, identity), true);
  assert.equal(await store.getRoute(oid), null);
  assert.equal((await store.listBypassRules())[0].userOid, oid);
  assert.equal(bypass.rows.get(`${tenant}/${rule.key}`).instanceId, undefined);
  await assert.rejects(store.isBypassed(otherOid, identity), { code: 'IDENTITY_CONFLICT' });
  await store.removeBypassRule(rule.key);
  assert.equal(await store.isBypassed(oid, identity), false);
  assert.equal(await store.getRoute(oid), null);
});

test('bypass does not materialize pending route and reserves its identity against reuse', async () => {
  const { store, routes } = fixture();
  const route = await store.saveRouteRule(routeInput);
  await store.addBypassRule(identity);
  assert.equal(await store.isBypassed(oid, identity), true);
  assert.equal(await store.getRoute(oid), null);
  assert.equal(routes.rows.get(`${tenant}/${route.key}`).instanceId, '1');
  await assert.rejects(store.resolveUserRoute(otherOid, identity, '0'), { code: 'IDENTITY_CONFLICT' });
  assert.equal((await store.resolveUserRoute(oid, identity, '0')).instanceId, '1');
});

test('simultaneous route and bypass identity claims cannot bind different OIDs', async () => {
  const { store, routes } = fixture();
  await store.saveRouteRule(routeInput);
  await store.addBypassRule(identity);
  routes.beforeTransaction = async () => {
    routes.beforeTransaction = undefined;
    assert.equal(await store.isBypassed(otherOid, identity), true);
  };
  await assert.rejects(store.resolveUserRoute(oid, identity, '0'), { code: 'IDENTITY_CONFLICT' });
  assert.equal(await store.getRoute(oid), null);
  assert.equal((await store.listBypassRules())[0].userOid, otherOid);
});

test('pending bypass removal winning authentication cannot be resurrected', async () => {
  const { store, bypass } = fixture();
  const rule = await store.addBypassRule(identity);
  bypass.beforeTransaction = async () => {
    bypass.beforeTransaction = undefined;
    await store.removeBypassRule(rule.key, rule.revision);
  };
  assert.equal(await store.isBypassed(oid, identity), false);
  assert.deepEqual(await store.listBypassRules(), []);
});

test('legacy bypass compatibility copies fields once; tombstones defeat rolling old rows and re-add is explicit', async () => {
  const { store, config, bypass } = fixture();
  const legacy = config.seed({ rowKey: `bypass:${oid}`, userOid: oid, ...identity, custom: 'retained' });
  assert.equal(await store.isBypassed(oid), true);
  const copied = bypass.rows.get(`${tenant}/bypass:${oid}`);
  assert.equal(copied.custom, 'retained');
  assert.equal(copied.legacyEtag, legacy.etag);
  await store.removeBypassRule(copied.rowKey, copied.etag);
  assert.equal(await store.isBypassed(oid), false);
  assert.deepEqual(await store.listBypassRules(), []);
  assert.deepEqual(config.rows.get(`${tenant}/bypass:${oid}`), legacy);
  const restored = await store.addBypassRule({ ...identity, userOid: oid });
  assert.equal(restored.userOid, oid);
  assert.equal(await store.isBypassed(oid), true);
  assert.equal(config.calls.some(call => ['create', 'update', 'transaction', 'delete'].includes(call[0])), false);
});

test('bound rule edits cannot replace its OID; alias reads return current canonical key and ETag', async () => {
  const { store, routes } = fixture();
  const home = await store.resolveUserRoute(oid, identity, '0');
  await assert.rejects(store.saveRouteRule({
    ...routeInput, key: oid, userOid: otherOid,
  }, home.revision), { code: 'IDENTITY_CONFLICT' });
  const changed = await store.saveRouteRule({
    ...routeInput, key: oid, userOid: oid, displayName: 'Edited Name',
  }, home.revision);
  const byEmail = await store.getRouteRule('upn:manual%40example.test');
  assert.deepEqual(byEmail, changed);
  assert.equal(byEmail.key, oid);
  assert.notEqual(byEmail.revision, home.revision);
  const alias = routes.rows.get(`${tenant}/upn:manual%40example.test`);
  assert.equal(alias.instanceId, undefined);
  assert.equal(alias.userOid, oid);
});

test('legacy OID rule without UPN can be enriched by a validated selected identity, not email alone', async () => {
  const { store } = fixture();
  const home = await store.assignRoute(oid, '0', 'init');
  await assert.rejects(store.saveRouteRule({ ...routeInput, key: oid }, home.revision), { code: 'IDENTITY_CONFLICT' });
  assert.equal((await store.getRoute(oid)).userUpn, undefined);
  const changed = await store.saveRouteRule({ ...routeInput, key: oid, userOid: oid }, home.revision);
  assert.equal(changed.userUpn, identity.userUpn);
  assert.equal(changed.userOid, oid);
  assert.equal(changed.createdAt, home.createdAt);
  assert.equal(changed.instanceId, '1');
  assert.deepEqual(await store.getRouteRule('upn:manual%40example.test'), changed);
});

test('canonical deletion clears every alias lookup but preserves identity, bypass, config and other tenants/users', async () => {
  const { store, routes, config, bypass } = fixture();
  await store.resolveUserRoute(oid, identity, '1');
  await store.rememberIdentity(oid, { userUpn: 'renamed@example.test', displayName: 'Renamed' });
  await store.addBypass(oid, { userUpn: 'renamed@example.test' });
  const other = await store.assignRoute(otherOid, '1', 'init');
  const foreign = routes.seed({ partitionKey: 'another-tenant', rowKey: oid, instanceId: '1' });
  const configBefore = structuredClone(config.rows);
  const bypassBefore = structuredClone(bypass.rows);
  const rule = await store.getRouteRule(oid);
  await store.deleteRouteRule('upn:manual%40example.test', rule.revision);
  assert.equal(await store.getRoute(oid), null);
  assert.equal(await store.getRouteRule(oid), null);
  assert.deepEqual(await store.listRoutes(), [other]);
  assert.deepEqual((await store.listRouteRules()).map(rule => rule.key), [otherOid]);
  for (const upn of [identity.userUpn, 'renamed@example.test']) {
    assert.equal(await store.getRouteByUpn(upn), null);
    assert.equal(await store.getRouteRule(`upn:${encodeURIComponent(upn)}`), null);
    assert.equal(routes.rows.get(`${tenant}/upn:${encodeURIComponent(upn)}`).userOid, oid);
    await assert.rejects(store.resolveUserRoute(otherOid, { userUpn: upn }, '0'), { code: 'IDENTITY_CONFLICT' });
  }
  assert.equal(routes.rows.get(`${tenant}/${oid}`).instanceId, undefined);
  assert.equal(routes.rows.get(`${tenant}/${oid}`).deleted, true);
  assert.deepEqual(routes.rows.get(`another-tenant/${oid}`), foreign);
  assert.deepEqual(config.rows, configBefore);
  assert.deepEqual(bypass.rows, bypassBefore);
  assert.equal((await store.resolve(oid)).kind, 'bypass');
  assert.equal(await store.getRoute(oid), null);
  await assert.rejects(store.saveRouteRule({
    ...routeInput, userUpn: 'unverified@example.test', key: oid, userOid: oid,
  }), { code: 'IDENTITY_CONFLICT' });
  await store.rememberIdentity(oid, { userUpn: 'latest@example.test' });
  assert.equal(await store.getRoute(oid), null);
  assert.equal(routes.calls.some(call => call[0] === 'delete'), false);
});

test('deleted homes allocate the current default once, with and without verified email, and can be manually re-added', async () => {
  for (const withIdentity of [false, true]) {
    const { store, routes, config, bypass } = fixture();
    await store.resolveUserRoute(oid, identity, '1');
    await store.deleteRouteRule(oid);
    await store.updateSettings({ enabled: true, defaultInstanceId: '0' }, (await store.getSettings()).revision);
    const second = new TableRoutingStore(tenant, routes, config, bypass);
    const assign = current => withIdentity
      ? current.resolveUserRoute(oid, identity, '0') : current.resolve(oid).then(result => result.route);
    const [first, next] = await Promise.all([assign(store), assign(second)]);
    assert.deepEqual(first, next);
    assert.equal(first.instanceId, '0');
    assert.equal(first.source, 'auto');
    await store.updateSettings({ enabled: true, defaultInstanceId: '1' }, (await store.getSettings()).revision);
    assert.equal((await store.resolve(oid)).route.instanceId, '0');
    assert.deepEqual(await store.getRouteByUpn(identity.userUpn), first);
    assert.equal((await store.listRoutes()).length, 1);
    await store.deleteRouteRule(oid, first.revision);
    const added = await store.saveRouteRule(routeInput);
    assert.equal(added.key, oid);
    assert.equal(added.source, 'admin');
    assert.equal((await store.resolveUserRoute(oid, identity, '0')).instanceId, '1');
  }
});

test('pending deletion with or without verified OID clears the destination without releasing identity claims', async () => {
  for (const verified of [false, true]) {
    const { store, routes, bypass } = fixture();
    const pending = await store.saveRouteRule(routeInput);
    if (verified) {
      await store.addBypassRule(identity);
      await store.isBypassed(oid, identity);
    }
    const bypassBefore = structuredClone(bypass.rows);
    const current = await store.getRouteRule(pending.key);
    await store.deleteRouteRule(current.key, current.revision);
    const tombstone = routes.rows.get(`${tenant}/${pending.key}`);
    assert.equal(tombstone.instanceId, undefined);
    assert.equal(tombstone.verifiedUserOid, verified ? oid : undefined);
    assert.equal(await store.getRouteRule(pending.key), null);
    assert.deepEqual(await store.listRouteRules(), []);
    assert.deepEqual(bypass.rows, bypassBefore);
    if (verified) {
      await assert.rejects(store.resolveUserRoute(otherOid, identity, '0'), { code: 'IDENTITY_CONFLICT' });
      assert.equal(routes.rows.get(`${tenant}/${oid}`).deleted, true);
      await store.removeBypass(oid);
    }
    await store.rememberIdentity(oid, identity);
    assert.equal(await store.getRoute(oid), null);
    assert.equal(routes.rows.get(`${tenant}/${oid}`).deleted, true);
    await assert.rejects(store.resolveUserRoute(otherOid, identity, '0'), { code: 'IDENTITY_CONFLICT' });
    const allocated = await store.resolveUserRoute(oid, identity, '0');
    assert.equal(allocated.instanceId, '0');
    assert.equal(allocated.source, 'auto');
    assert.equal(routes.rows.get(`${tenant}/${pending.key}`).instanceId, undefined);
  }
});

test('pending tombstones support explicit re-add and retain verified OID during manual edits', async () => {
  const { store, routes } = fixture();
  const pending = await store.saveRouteRule(routeInput);
  await store.deleteRouteRule(pending.key, pending.revision);
  await store.rememberIdentity(oid, identity);
  const restored = await store.saveRouteRule({ ...routeInput, instanceId: '0' });
  assert.equal(restored.key, pending.key);
  assert.equal(routes.rows.get(`${tenant}/${pending.key}`).verifiedUserOid, oid);
  await assert.rejects(store.resolveUserRoute(otherOid, identity, '1'), { code: 'IDENTITY_CONFLICT' });
  assert.equal((await store.resolveUserRoute(oid, identity, '1')).instanceId, '0');
});

test('deleting canonical or verified pending rules also removes other pending destinations for that OID', async () => {
  for (const byPending of [false, true]) {
    const { store, routes } = fixture();
    await store.assignRoute(oid, '1', 'init');
    const pending = await store.saveRouteRule(routeInput);
    await store.addBypassRule(identity);
    await store.isBypassed(oid, identity);
    const key = byPending ? pending.key : oid;
    await store.deleteRouteRule(key, (await store.getRouteRule(key)).revision);
    assert.equal(await store.getRoute(oid), null);
    assert.equal(await store.getRouteRule(pending.key), null);
    assert.equal(routes.rows.get(`${tenant}/${pending.key}`).instanceId, undefined);
    await store.removeBypass(oid);
    assert.equal((await store.resolveUserRoute(oid, identity, '0')).instanceId, '0');
  }
});

test('delete rejects stale revisions before and after removal/recreation, and missing deletes are idempotent only without ETag', async () => {
  const { store } = fixture();
  for (const key of [oid, 'upn:missing%40example.test']) {
    await store.deleteRouteRule(key);
    for (const revision of ['', '*', 'stale']) await assert.rejects(store.deleteRouteRule(key, revision), RoutingConflictError);
  }
  const pending = await store.saveRouteRule(routeInput);
  const edited = await store.saveRouteRule({ ...routeInput, instanceId: '0' }, pending.revision);
  await assert.rejects(store.deleteRouteRule(pending.key, pending.revision), RoutingConflictError);
  await store.deleteRouteRule(edited.key, edited.revision);
  await store.deleteRouteRule(edited.key);
  await assert.rejects(store.deleteRouteRule(edited.key, edited.revision), RoutingConflictError);
  await assert.rejects(store.saveRouteRule(routeInput, edited.revision), RoutingConflictError);
  const added = await store.saveRouteRule(routeInput);
  await assert.rejects(store.deleteRouteRule(added.key, edited.revision), RoutingConflictError);
  assert.deepEqual(await store.getRouteRule(added.key), added);
  await assert.rejects(store.deleteRouteRule('invalid/key'), RoutingStoreError);
});

test('edit or binding winning a conditional delete conflicts rather than removing the newer rule', async () => {
  for (const bind of [false, true]) {
    const { store, routes } = fixture();
    const pending = await store.saveRouteRule(routeInput);
    routes.beforeTransaction = async () => {
      routes.beforeTransaction = undefined;
      if (bind) await store.resolveUserRoute(oid, identity, '0');
      else await store.saveRouteRule({ ...routeInput, instanceId: '0' }, pending.revision);
    };
    await assert.rejects(store.deleteRouteRule(pending.key, pending.revision), RoutingConflictError);
    assert.equal((await store.getRouteRule(pending.key)).instanceId, bind ? '1' : '0');
  }
});

test('delete winning a binding or edit race cannot restore the old pending destination', async () => {
  for (const bind of [false, true]) {
    const { store, routes } = fixture();
    const pending = await store.saveRouteRule(routeInput);
    routes.beforeTransaction = async () => {
      routes.beforeTransaction = undefined;
      await store.deleteRouteRule(pending.key, pending.revision);
    };
    if (bind) assert.equal((await store.resolveUserRoute(oid, identity, '0')).instanceId, '0');
    else {
      await assert.rejects(store.saveRouteRule({ ...routeInput, instanceId: '0' }, pending.revision), RoutingConflictError);
      assert.equal(await store.getRouteRule(pending.key), null);
    }
  }
});

test('deleted home re-add uses ETag compare-and-swap against concurrent admin assignment', async () => {
  const { store, routes } = fixture();
  await store.resolveUserRoute(oid, identity, '1');
  await store.deleteRouteRule(oid);
  routes.beforeTransaction = async () => {
    routes.beforeTransaction = undefined;
    await store.saveRouteRule(routeInput);
  };
  assert.equal((await store.resolveUserRoute(oid, identity, '0')).instanceId, '1');
  const home = await store.getRouteRule(oid);
  await store.deleteRouteRule(oid, home.revision);
  routes.beforeTransaction = async () => {
    routes.beforeTransaction = undefined;
    await store.resolveUserRoute(oid, identity, '0');
  };
  await assert.rejects(store.saveRouteRule(routeInput), RoutingConflictError);
  assert.equal((await store.getRoute(oid)).instanceId, '0');
});

test('re-add through a deleted alias still targets its bound OID, never another user', async () => {
  const { store } = fixture();
  await store.resolveUserRoute(oid, identity, '1');
  await store.resolveUserRoute(otherOid, { userUpn: 'other@example.test' }, '0');
  await store.deleteRouteRule(oid);
  await store.deleteRouteRule(otherOid);
  await assert.rejects(store.saveRouteRule({
    ...routeInput, key: 'upn:other%40example.test', userOid: oid,
  }), { code: 'IDENTITY_CONFLICT' });
  assert.deepEqual(await store.listRouteRules(), []);
  assert.equal((await store.saveRouteRule({ ...routeInput, key: 'upn:manual%40example.test' })).key, oid);
  assert.equal(await store.getRoute(otherOid), null);
});

test('delete never refreshes its selected pending ETag while scanning other bound pending rules', async () => {
  const { store, routes } = fixture();
  const pending = await store.saveRouteRule(routeInput);
  await store.addBypassRule(identity);
  await store.isBypassed(oid, identity);
  const current = await store.getRouteRule(pending.key);
  const list = routes.listEntities.bind(routes);
  routes.listEntities = async function* (options) {
    routes.listEntities = list;
    await store.saveRouteRule({ ...routeInput, instanceId: '0' }, current.revision);
    yield* list(options);
  };
  await assert.rejects(store.deleteRouteRule(pending.key, current.revision), RoutingConflictError);
  assert.equal((await store.getRouteRule(pending.key)).instanceId, '0');
  assert.equal(await store.getRoute(oid), null);
});
