// Copyright (c) Microsoft Corporation.
// Licensed under the MIT License.

import assert from 'node:assert/strict';
import test from 'node:test';
import { parsePreparationArgs, prepareRouting } from '../scripts/prepare-instance-routing.mjs';

const tenant = '11111111-1111-1111-1111-111111111111';
const admin = '22222222-2222-2222-2222-222222222222';
const user = 'aaaaaaaa-aaaa-aaaa-aaaa-aaaaaaaaaaaa';
const owner = 'bbbbbbbb-bbbb-bbbb-bbbb-bbbbbbbbbbbb';
const args = [
  '--table-endpoint', 'https://example.table.core.windows.net', '--tenant-id', tenant,
  '--instance-id', '1', '--base-url', 'https://instance1.example',
  '--admin-oid', admin, '--legacy-table', 'customRegistry',
  '--known-instance', '0=https://legacy.example',
];

class FakeTable {
  entities;
  writes = 0;
  beforeCreate;
  beforeUpdate;
  constructor(entities = []) { this.entities = structuredClone(entities); }
  async *listEntities({ queryOptions }) {
    const pk = /PartitionKey eq '([^']+)'/.exec(queryOptions.filter)[1];
    if (this.onlyPartition) assert.equal(pk, this.onlyPartition);
    yield* this.entities.filter(row => row.partitionKey === pk);
  }
  async getEntity(pk, rk) { return this.entities.find(row => row.partitionKey === pk && row.rowKey === rk); }
  async createEntity(entity) {
    this.beforeCreate?.(entity);
    if (await this.getEntity(entity.partitionKey, entity.rowKey)) {
      throw Object.assign(new Error('exists'), { statusCode: 409 });
    }
    this.writes++;
    this.entities.push({ ...entity, etag: `etag:${this.writes}` });
  }
  async updateEntity(entity, mode, { etag }) {
    assert.equal(mode, 'Merge');
    this.beforeUpdate?.(entity);
    const current = await this.getEntity(entity.partitionKey, entity.rowKey);
    if (!current || current.etag !== etag) throw Object.assign(new Error('stale'), { statusCode: 412 });
    this.writes++;
    Object.assign(current, entity, { etag: `etag:${this.writes}` });
  }
}

function fixture() {
  const tables = [];
  return {
    legacy: Object.assign(new FakeTable([
      { partitionKey: 'user', rowKey: user, oid: user.toUpperCase() },
      { partitionKey: 'user', rowKey: owner, oid: owner },
    ]), { onlyPartition: 'user' }),
    routes: new FakeTable(), config: new FakeTable(), bypass: new FakeTable(),
    service: { createTable: async name => { tables.push(name); } }, tables,
  };
}

test('catalog-only point-reads selected config keys, never scans or imports users/bots/notes/rules', async () => {
  const clients = fixture();
  const oldSettings = { partitionKey: tenant, rowKey: 'settings', enabled: true, defaultInstanceId: '9', etag: 'unchanged' };
  const oldCatalog = { partitionKey: tenant, rowKey: 'instance:0', instanceId: '0', baseUrl: 'https://legacy.example', etag: 'catalog' };
  clients.config.entities.push(oldSettings, oldCatalog,
    { partitionKey: tenant, rowKey: `bypass:${user}`, userOid: user, etag: 'legacy-bypass' },
    { partitionKey: tenant, rowKey: 'instance:9', instanceId: '9', baseUrl: 'https://other.example' });
  clients.routes.entities.push({ partitionKey: tenant, rowKey: user, instanceId: '7' });
  clients.bypass.entities.push({ partitionKey: tenant, rowKey: `bypass:${user}`, deleted: true });
  const before = structuredClone([clients.legacy.entities, clients.routes.entities, clients.bypass.entities, clients.config.entities]);
  for (const table of [clients.legacy, clients.routes, clients.bypass, clients.config]) {
    table.listEntities = () => { throw new Error('catalog-only must not scan any table'); };
  }
  const get = clients.config.getEntity.bind(clients.config);
  clients.config.getEntity = (pk, rk) => {
    assert.ok(['settings', 'instance:0', 'instance:1'].includes(rk));
    return get(pk, rk);
  };
  const options = parsePreparationArgs([...args, '--catalog-only']);
  const dry = await prepareRouting(clients, options);
  assert.equal(dry.planned, 1);
  assert.equal(dry.legacyUsers + clients.config.writes + clients.tables.length, 0);
  const applied = await prepareRouting(clients, { ...options, apply: true });
  assert.deepEqual(applied.conflicts, []);
  assert.equal(applied.inserted, 1);
  assert.deepEqual([clients.legacy.entities, clients.routes.entities, clients.bypass.entities, clients.config.entities.slice(0, -1)], before);
  assert.deepEqual(clients.tables, ['customRegistryI1', 'adminsettingsI1', 'conversationrefsI1', 'customRegistry', 'userroutes', 'routeconfig', 'userbypass']);
  assert.equal((await prepareRouting(clients, { ...options, apply: true })).inserted, 0);
});

test('catalog-only initializes absent disabled settings and catalogs; conflicts never overwrite', async () => {
  const clients = fixture();
  clients.legacy = clients.routes = clients.bypass = undefined;
  clients.config.listEntities = () => { throw new Error('no scans'); };
  const get = clients.config.getEntity.bind(clients.config);
  clients.config.getEntity = async (pk, rk) => {
    const entity = await get(pk, rk);
    if (!entity) throw Object.assign(new Error('missing'), { statusCode: 404 });
    return entity;
  };
  // FakeTable.createEntity expects undefined for absence, unlike the real SDK.
  clients.config.createEntity = async entity => {
    if (await get(entity.partitionKey, entity.rowKey)) throw Object.assign(new Error('exists'), { statusCode: 409 });
    clients.config.entities.push({ ...entity });
    clients.config.writes++;
  };
  const options = parsePreparationArgs([...args, '--catalog-only', '--apply']);
  const result = await prepareRouting(clients, options);
  assert.equal(result.inserted, 3);
  assert.deepEqual(await get(tenant, 'settings'), { partitionKey: tenant, rowKey: 'settings', enabled: false, defaultInstanceId: '0' });
  const changed = { ...options, instances: new Map([['0', 'https://legacy.example'], ['1', 'https://conflict.example']]) };
  const count = clients.tables.length;
  const conflict = await prepareRouting(clients, changed);
  assert.equal(conflict.conflicts.length, 1);
  assert.equal(clients.tables.length, count);
  assert.equal((await get(tenant, 'instance:1')).baseUrl, 'https://instance1.example');
});

test('isolated catalog initializes only its selected nonzero instance as default', async () => {
  const clients = fixture();
  clients.legacy = clients.routes = clients.bypass = undefined;
  clients.config.listEntities = () => { throw new Error('no scans'); };
  const get = clients.config.getEntity.bind(clients.config);
  clients.config.getEntity = async (pk, rk) => {
    const entity = await get(pk, rk);
    if (!entity) throw Object.assign(new Error('missing'), { statusCode: 404 });
    return entity;
  };
  clients.config.createEntity = async entity => {
    if (await get(entity.partitionKey, entity.rowKey)) throw Object.assign(new Error('exists'), { statusCode: 409 });
    clients.config.entities.push({ ...entity });
    clients.config.writes++;
  };
  const isolatedArgs = args.filter((value, index) => value !== '--known-instance'
    && args[index - 1] !== '--known-instance');
  const options = parsePreparationArgs([
    ...isolatedArgs, '--catalog-only', '--isolated-catalog', '--apply',
  ]);
  const result = await prepareRouting(clients, options);
  assert.equal(result.inserted, 2);
  assert.deepEqual(await get(tenant, 'settings'), {
    partitionKey: tenant, rowKey: 'settings', enabled: false, defaultInstanceId: '1',
  });
  assert.equal((await get(tenant, 'instance:1')).baseUrl, 'https://instance1.example');
  assert.equal(await get(tenant, 'instance:0'), undefined);
});

test('catalog-only surfaces concurrent incompatible catalog insert without replacing it', async () => {
  const clients = fixture();
  clients.config.beforeCreate = entity => {
    if (entity.rowKey === 'instance:1') clients.config.entities.push({ ...entity, baseUrl: 'https://winner.example' });
  };
  const result = await prepareRouting(clients, parsePreparationArgs([...args, '--catalog-only', '--apply']));
  assert.equal(result.conflicts.length, 1);
  assert.equal((await clients.config.getEntity(tenant, 'instance:1')).baseUrl, 'https://winner.example');
  assert.equal(clients.routes.writes + clients.bypass.writes, 0);
});

test('preparation requires every target, canonical IDs, safe origins, and instance zero catalog', () => {
  assert.throws(() => parsePreparationArgs([]), /required/);
  assert.equal(parsePreparationArgs(args).apply, false);
  assert.throws(() => parsePreparationArgs([...args, '--apply', '--dry-run']), /mutually exclusive/);
  assert.throws(() => parsePreparationArgs(args.slice(0, -2)), /instance 0/);
  for (const [flag, bad] of [
    ['--instance-id', '01'], ['--tenant-id', "x' or true"],
    ['--base-url', 'https://evil.example/path'], ['--table-endpoint', 'http://example'],
    ['--legacy-table', 'a'.repeat(63)],
  ]) {
    const changed = [...args];
    changed[changed.indexOf(flag) + 1] = bad;
    assert.throws(() => parsePreparationArgs(changed));
  }
});

test('dry-run backfills user identities without writes, and apply is idempotent', async () => {
  const clients = fixture();
  const options = parsePreparationArgs(args);
  const dry = await prepareRouting(clients, options);
  assert.equal(dry.uniqueUsers, 2);
  assert.equal(dry.duplicates, 0);
  assert.equal(dry.planned, 5);
  assert.equal(clients.routes.writes + clients.config.writes + clients.tables.length, 0);
  const first = await prepareRouting(clients, { ...options, apply: true });
  assert.equal(first.inserted, 5);
  assert.deepEqual(clients.tables, ['customRegistryI1', 'adminsettingsI1', 'conversationrefsI1', 'userroutes', 'routeconfig', 'userbypass']);
  for (const row of clients.routes.entities) {
    assert.equal(row.partitionKey, tenant);
    assert.equal(row.instanceId, '0');
    assert.equal(row.source, 'init');
    assert.ok(!Number.isNaN(Date.parse(row.createdAt)));
  }
  const second = await prepareRouting(clients, { ...options, apply: true });
  assert.equal(second.planned, 0);
  assert.equal(second.inserted, 0);
  const settings = await clients.config.getEntity(tenant, 'settings');
  assert.equal(settings.enabled, false);
  assert.equal(settings.defaultInstanceId, '0');
});

test('existing settings and destinations are preserved; conflicting catalogs abort before writes', async () => {
  const clients = fixture();
  clients.config.entities.push({ partitionKey: tenant, rowKey: 'settings', enabled: true, defaultInstanceId: '7', etag: 'original' });
  const options = { ...parsePreparationArgs(args), apply: true };
  await prepareRouting(clients, options);
  assert.deepEqual(await clients.config.getEntity(tenant, 'settings'), {
    partitionKey: tenant, rowKey: 'settings', enabled: true, defaultInstanceId: '7', etag: 'original',
  });
  const conflicted = fixture();
  conflicted.routes.entities.push({ partitionKey: tenant, rowKey: user, instanceId: '2' });
  conflicted.config.entities.push({ partitionKey: tenant, rowKey: 'instance:1', instanceId: '1', baseUrl: 'https://different.example' });
  const result = await prepareRouting(conflicted, options);
  assert.equal(result.conflicts.length, 1);
  assert.equal(result.inserted + conflicted.tables.length, 0);
});

test('concurrent user assignment wins and cannot be overwritten', async () => {
  const clients = fixture();
  clients.routes.beforeCreate = entity => {
    clients.routes.entities.push({ ...entity, instanceId: '8', etag: 'winner' });
  };
  const result = await prepareRouting(clients, { ...parsePreparationArgs(args), apply: true });
  assert.equal(result.conflicts.length, 0);
  assert.equal(clients.routes.writes, 0);
  assert.equal((await clients.routes.getEntity(tenant, user)).instanceId, '8');
});

test('prep preserves deleted canonical and pending routes without destinations, enrichment or resurrection', async () => {
  for (const kind of ['canonical', 'pending', 'verified-pending', 'renamed-verified-pending']) {
    const clients = fixture();
    Object.assign(clients.legacy.entities[0], { upn: 'known@example.test', name: 'Legacy Name' });
    const deleted = {
      partitionKey: tenant, rowKey: kind === 'canonical' ? user : 'upn:known%40example.test',
      deleted: true, userUpn: 'known@example.test', displayName: 'Current Name', etag: 'deleted',
      ...(kind === 'canonical' ? { userOid: user } : kind.includes('verified-pending') ? { verifiedUserOid: user } : {}),
    };
    if (kind === 'renamed-verified-pending') clients.legacy.entities[0].upn = 'renamed@example.test';
    clients.routes.entities.push(deleted);
    for (const apply of [false, true, true]) {
      const result = await prepareRouting(clients, { ...parsePreparationArgs(args), apply });
      assert.deepEqual(result.conflicts, []);
      assert.deepEqual(await clients.routes.getEntity(tenant, deleted.rowKey), deleted);
      const home = await clients.routes.getEntity(tenant, user);
      assert.equal(home?.instanceId, undefined);
      if (apply) assert.equal((await clients.routes.getEntity(tenant, owner)).instanceId, '0');
    }
  }
});

test('deletion winning prep insertion preserves the tombstone and skips pending-email canonical backfill', async () => {
  for (const pending of [false, true]) {
    const clients = fixture();
    if (pending) Object.assign(clients.legacy.entities[0], { upn: 'known@example.test' });
    clients.routes.beforeCreate = entity => {
      if (entity.rowKey !== (pending ? 'upn:known%40example.test' : user)) return;
      clients.routes.entities.push({
        partitionKey: tenant, rowKey: entity.rowKey, deleted: true, etag: 'deleted',
        ...(pending ? { userUpn: 'known@example.test' } : { userOid: user }),
      });
    };
    const result = await prepareRouting(clients, { ...parsePreparationArgs(args), apply: true });
    assert.deepEqual(result.conflicts, []);
    assert.equal((await clients.routes.getEntity(tenant, user))?.instanceId, undefined);
    assert.equal((await clients.routes.getEntity(tenant, owner)).instanceId, '0');
    if (pending) assert.equal(await clients.routes.getEntity(tenant, user), undefined);
  }
});

test('concurrent canonical row with mismatched identity is never accepted as an existing home', async () => {
  const clients = fixture();
  clients.routes.beforeCreate = entity => {
    clients.routes.entities.push({ ...entity, userOid: owner, etag: 'winner' });
  };
  const result = await prepareRouting(clients, { ...parsePreparationArgs(args), apply: true });
  assert.equal(result.conflicts.length, 1);
  assert.equal(clients.routes.writes, 0);
});

test('malformed legacy identities abort apply without creating tables or entities', async () => {
  const clients = fixture();
  clients.legacy.entities.push({ partitionKey: 'user', rowKey: 'invalid', oid: 'not-an-oid' });
  const result = await prepareRouting(clients, { ...parsePreparationArgs(args), apply: true });
  assert.equal(result.invalid, 1);
  assert.equal(result.conflicts.length, 1);
  assert.equal(result.inserted + clients.tables.length, 0);
});

test('known legacy users gain names and aliases; missing names retain OID fallback', async () => {
  const clients = fixture();
  Object.assign(clients.legacy.entities[0], { upn: ' Guest#EXT#@Example.test ', name: ' Guest ' });
  const options = parsePreparationArgs(args);
  const dry = await prepareRouting(clients, options);
  assert.equal(dry.planned, 6);
  assert.equal(clients.routes.writes + clients.config.writes + clients.tables.length, 0);
  const result = await prepareRouting(clients, { ...options, apply: true });
  assert.deepEqual(result.conflicts, []);
  const home = await clients.routes.getEntity(tenant, user);
  assert.equal(home.userUpn, 'guest#ext#@example.test');
  assert.equal(home.displayName, 'Guest');
  const alias = await clients.routes.getEntity(tenant, 'upn:guest%23ext%23%40example.test');
  assert.equal(alias.userOid, user);
  assert.equal(alias.instanceId, undefined);
  assert.equal((await clients.routes.getEntity(tenant, owner)).userUpn, undefined);
  const again = await prepareRouting(clients, { ...options, apply: true });
  assert.equal(again.planned, 0);
});

test('existing home and bypass enrichment preserves source/time/home and retained aliases', async () => {
  const clients = fixture();
  const original = { partitionKey: tenant, rowKey: user, instanceId: '0', createdAt: '2025-01-01T00:00:00Z', source: 'auto', etag: 'original', userUpn: 'old@example.test' };
  clients.routes.entities.push({ ...original }, {
    partitionKey: tenant, rowKey: 'upn:old%40example.test', userOid: user, userUpn: 'old@example.test',
  });
  clients.config.entities.push({ partitionKey: tenant, rowKey: `bypass:${user}`, userOid: user, etag: 'bypass-original' });
  Object.assign(clients.legacy.entities[0], { upn: 'new@example.test', name: 'New Name' });
  const options = parsePreparationArgs(args);
  await prepareRouting(clients, options);
  assert.deepEqual(await clients.routes.getEntity(tenant, user), original);
  assert.equal(clients.routes.writes + clients.config.writes + clients.tables.length, 0);
  const result = await prepareRouting(clients, { ...options, apply: true });
  assert.equal(result.enriched, 1);
  assert.deepEqual(result.conflicts, []);
  const home = await clients.routes.getEntity(tenant, user);
  assert.equal(home.instanceId, original.instanceId);
  assert.equal(home.createdAt, original.createdAt);
  assert.equal(home.source, original.source);
  assert.equal(home.userUpn, 'new@example.test');
  assert.equal(home.displayName, 'New Name');
  assert.equal((await clients.config.getEntity(tenant, `bypass:${user}`)).userUpn, undefined);
  assert.equal((await clients.bypass.getEntity(tenant, `bypass:${user}`)).userUpn, 'new@example.test');
  assert.equal((await clients.bypass.getEntity(tenant, `bypass:${user}`)).legacyEtag, 'bypass-original');
  assert.equal((await clients.routes.getEntity(tenant, 'upn:old%40example.test')).userOid, user);
});

test('ambiguous known users and reused UPNs abort the entire plan before writes', async () => {
  for (const scenario of ['duplicate-upn', 'duplicate-oid', 'bound-alias', 'invalid-upn', 'invalid-key', 'bad-type']) {
    const clients = fixture();
    Object.assign(clients.legacy.entities[0], { upn: 'known@example.test' });
    if (scenario === 'duplicate-upn') clients.legacy.entities.push({ partitionKey: 'user', rowKey: owner, oid: owner, upn: 'KNOWN@EXAMPLE.TEST' });
    if (scenario === 'duplicate-oid') clients.legacy.entities.push({ partitionKey: 'user', rowKey: user, oid: user, upn: 'different@example.test' });
    if (scenario === 'bound-alias') clients.routes.entities.push({ partitionKey: tenant, rowKey: 'upn:known%40example.test', userOid: owner, userUpn: 'known@example.test' });
    if (scenario === 'invalid-upn') clients.legacy.entities[0].upn = '*@example.test';
    if (scenario === 'invalid-key') clients.legacy.entities[0].rowKey = owner;
    if (scenario === 'bad-type') clients.legacy.entities[0].upn = 17;
    const result = await prepareRouting(clients, { ...parsePreparationArgs(args), apply: true });
    assert.ok(result.conflicts.length, scenario);
    assert.equal(clients.routes.writes + clients.config.writes + clients.tables.length, 0, scenario);
  }
});

test('missing and unknown legacy UPNs retain OID fallback, never invent live identities', async () => {
  for (const upn of [undefined, null, '', '  ', 'Unknown']) {
    const clients = fixture();
    Object.assign(clients.legacy.entities[0], { upn, name: 'Not enough identity evidence' });
    const result = await prepareRouting(clients, { ...parsePreparationArgs(args), apply: true });
    assert.deepEqual(result.conflicts, []);
    assert.equal(clients.routes.entities.length, 2);
    assert.equal((await clients.routes.getEntity(tenant, user)).userUpn, undefined);
  }
});

test('concurrent alias claims or metadata writes fail explicitly without rebinding or relocation', async () => {
  for (const scenario of ['alias', 'metadata']) {
    const clients = fixture();
    Object.assign(clients.legacy.entities[0], { upn: 'known@example.test' });
    if (scenario === 'alias') {
      clients.routes.beforeCreate = entity => {
        if (entity.rowKey.startsWith('upn:')) clients.routes.entities.push({ ...entity, userOid: owner });
      };
    } else {
      clients.routes.entities.push({ partitionKey: tenant, rowKey: user, instanceId: '0', etag: 'original' });
      clients.routes.beforeUpdate = () => { clients.routes.entities.find(row => row.rowKey === user).etag = 'concurrent'; };
    }
    const result = await prepareRouting(clients, { ...parsePreparationArgs(args), apply: true });
    assert.equal(result.conflicts.length, 1);
    if (scenario === 'alias') {
      assert.equal((await clients.routes.getEntity(tenant, 'upn:known%40example.test')).userOid, owner);
      assert.equal(await clients.routes.getEntity(tenant, user), undefined);
    } else {
      assert.equal((await clients.routes.getEntity(tenant, user)).instanceId, '0');
      assert.equal((await clients.routes.getEntity(tenant, user)).userUpn, undefined);
    }
  }
});

test('prep preserves nonzero TEST homes and every existing dedicated bypass including removals', async () => {
  const clients = fixture();
  const home = { partitionKey: tenant, rowKey: user, instanceId: '1', source: 'admin', createdAt: '2025-01-01T00:00:00Z', etag: 'test-home' };
  const old = { partitionKey: tenant, rowKey: `bypass:${user}`, userOid: user, etag: 'legacy', userUpn: 'old@example.test', displayName: 'Old' };
  const tombstone = { partitionKey: tenant, rowKey: old.rowKey, userOid: user, deleted: true, etag: 'removed' };
  clients.routes.entities.push(home);
  clients.config.entities.push(old);
  clients.bypass.entities.push(tombstone);
  const result = await prepareRouting(clients, { ...parsePreparationArgs(args), apply: true });
  assert.deepEqual(result.conflicts, []);
  assert.deepEqual(await clients.routes.getEntity(tenant, user), home);
  assert.deepEqual(await clients.config.getEntity(tenant, old.rowKey), old);
  assert.deepEqual(await clients.bypass.getEntity(tenant, old.rowKey), tombstone);
  assert.ok(clients.tables.includes('userbypass'));
  assert.ok(!clients.tables.includes('userbypassI1'));
});

test('prep copies bypass for identities absent from Users, retaining fields and source ETag without deleting source', async () => {
  const clients = fixture();
  const unknown = 'cccccccc-cccc-cccc-cccc-cccccccccccc';
  const old = { partitionKey: tenant, rowKey: `bypass:${unknown}`, userOid: unknown, userUpn: 'absent@example.test', displayName: 'Absent', createdAt: '2024-01-01', etag: 'legacy-etag' };
  clients.config.entities.push(old);
  const options = parsePreparationArgs(args);
  const dry = await prepareRouting(clients, options);
  assert.equal(dry.conflicts.length, 0);
  assert.equal(clients.bypass.writes, 0);
  const result = await prepareRouting(clients, { ...options, apply: true });
  assert.deepEqual(result.conflicts, []);
  const copy = await clients.bypass.getEntity(tenant, old.rowKey);
  assert.equal(copy.userUpn, old.userUpn);
  assert.equal(copy.createdAt, old.createdAt);
  assert.equal(copy.legacyEtag, old.etag);
  assert.deepEqual(await clients.config.getEntity(tenant, old.rowKey), old);
  const second = await prepareRouting(clients, { ...options, apply: true });
  assert.equal(second.planned, 0);
});

test('concurrent bypass removals win over preparation without resurrection', async () => {
  const clients = fixture();
  const rowKey = `bypass:${user}`;
  clients.config.entities.push({ partitionKey: tenant, rowKey, userOid: user, etag: 'legacy' });
  clients.bypass.beforeCreate = entity => {
    clients.bypass.entities.push({ partitionKey: tenant, rowKey: entity.rowKey, deleted: true, etag: 'removed' });
  };
  const result = await prepareRouting(clients, { ...parsePreparationArgs(args), apply: true });
  assert.deepEqual(result.conflicts, []);
  assert.equal(clients.bypass.writes, 0);
  assert.equal((await clients.bypass.getEntity(tenant, rowKey)).deleted, true);
  assert.equal((await clients.config.getEntity(tenant, rowKey)).etag, 'legacy');
});

test('legacy bypass changed since planning is not copied with a stale ETag', async () => {
  const clients = fixture();
  const rowKey = `bypass:${user}`;
  clients.config.entities.push({ partitionKey: tenant, rowKey, userOid: user, etag: 'legacy' });
  clients.service.createTable = async () => { (await clients.config.getEntity(tenant, rowKey)).etag = 'changed'; };
  const result = await prepareRouting(clients, { ...parsePreparationArgs(args), apply: true });
  assert.equal(result.conflicts.length, 1);
  assert.match(result.conflicts[0].reason, /changed concurrently/);
  assert.equal(clients.bypass.writes, 0);
});

test('preparation never consumes or overwrites a pending admin email rule', async () => {
  const clients = fixture();
  Object.assign(clients.legacy.entities[0], { upn: 'manual@example.test', name: 'Legacy' });
  const rule = { partitionKey: tenant, rowKey: 'upn:manual%40example.test', userUpn: 'manual@example.test', displayName: 'Manual', instanceId: '1', source: 'admin', createdAt: '2025-01-01T00:00:00Z', etag: 'manual' };
  clients.routes.entities.push(rule);
  const result = await prepareRouting(clients, { ...parsePreparationArgs(args), apply: true });
  assert.deepEqual(result.conflicts, []);
  assert.deepEqual(await clients.routes.getEntity(tenant, rule.rowKey), rule);
  assert.equal(await clients.routes.getEntity(tenant, user), undefined);
});
