// Copyright (c) Microsoft Corporation.
// Licensed under the MIT License.

import assert from 'node:assert/strict';
import test from 'node:test';
import { parsePreparationArgs, prepareRouting } from '../scripts/prepare-instance-routing.mjs';
import { TableRoutingStore } from '../dist/portal/routing-store.js';
import { encodeSetting } from '../dist/registry/setting-entity.js';

const tenant = '11111111-1111-1111-1111-111111111111';
const alice = 'aaaaaaaa-aaaa-aaaa-aaaa-aaaaaaaaaaaa';
const bob = 'bbbbbbbb-bbbb-bbbb-bbbb-bbbbbbbbbbbb';
const owner = 'cccccccc-cccc-4ccc-8ccc-cccccccccccc';
const key = email => `upn:${encodeURIComponent(email)}`;
const args = [
  '--creators-only', '--table-endpoint', 'https://example.table.core.windows.net',
  '--tenant-id', tenant, '--admin-oid', owner, '--instance-id', '0',
  '--base-url', 'https://zero.example', '--legacy-table', 'registry',
];

class Table {
  writes = 0;
  transactions = [];
  beforeTransaction;
  constructor(entities = []) { this.entities = structuredClone(entities); }
  async getEntity(pk, rk) {
    const row = this.entities.find(row => row.partitionKey === pk && row.rowKey === rk);
    if (!row) throw Object.assign(new Error('missing'), { statusCode: 404, code: 'ResourceNotFound' });
    return structuredClone(row);
  }
  async *listEntities({ queryOptions: { filter } }) {
    const pk = /PartitionKey eq '([^']+)'/.exec(filter)[1];
    assert.ok(['user', tenant].includes(pk), 'never scans bots, settings, or Notes');
    yield* structuredClone(this.entities.filter(row => row.partitionKey === pk));
  }
  async submitTransaction(actions) {
    this.beforeTransaction?.(actions);
    assert.ok(actions.every(([action, entity]) => action === 'create' && entity.partitionKey === tenant));
    if (actions.some(([, entity]) => this.entities.some(row =>
      row.partitionKey === entity.partitionKey && row.rowKey === entity.rowKey))) {
      throw Object.assign(new Error('exists'), { statusCode: 409 });
    }
    this.transactions.push(structuredClone(actions));
    for (const [, entity] of actions) this.entities.push({ ...entity, etag: `insert-${++this.writes}` });
  }
}

function fixture(creators = ['alice@example.com']) {
  return {
    legacy: new Table([
      { partitionKey: 'setting', rowKey: 'allowed_creators', value: JSON.stringify(creators), etag: 'creators-1' },
      { partitionKey: 'user', rowKey: alice, oid: alice, upn: 'alice@example.com', name: 'Alice' },
      { partitionKey: 'user', rowKey: bob, oid: bob, upn: 'bob@example.com', name: 'alice@example.com' },
      { partitionKey: 'user', rowKey: owner, oid: owner, upn: 'owner@contoso.com', name: 'Owner' },
      { partitionKey: 'bot', rowKey: 'bot', ownerOid: bob },
      { partitionKey: 'setting', rowKey: 'admin_list', value: JSON.stringify([bob]) },
    ]),
    routes: new Table(),
    config: new Table([
      { partitionKey: tenant, rowKey: 'settings', enabled: true, defaultInstanceId: '0', etag: 'config-1' },
      { partitionKey: tenant, rowKey: 'instance:0', instanceId: '0', baseUrl: 'https://zero.example', etag: 'catalog-1' },
    ]),
    // Intentionally no bypass or service clients: this mode must never use them.
  };
}

const options = (apply = false) => ({ ...parsePreparationArgs(args), apply });
const route = (rowKey, fields = {}) => ({
  partitionKey: tenant, rowKey, createdAt: '2026-09-09T00:00:00Z', source: 'admin', etag: 'old', ...fields,
});

test('creator-only preparation reads chunked settings and rejects corrupt chunks before writes', async () => {
  const creators = Array.from({ length: 1544 }, (_, i) => `user${i}@example.invalid`);
  assert.ok(Buffer.byteLength(JSON.stringify(creators), 'utf16le') > 65536);
  const clients = fixture();
  clients.legacy.entities[0] = { ...encodeSetting('allowed_creators', creators), etag: 'creators-2' };
  const result = await prepareRouting(clients, options());
  assert.equal(result.rawEntries, creators.length);
  assert.equal(result.planned, creators.length);
  assert.equal(clients.routes.writes, 0);
  delete clients.legacy.entities[0].value1;
  await assert.rejects(prepareRouting(clients, options(true)), /Invalid setting/);
  assert.equal(clients.routes.writes, 0);
});

test('CLI creator-only scope, exclusions and dry-run safety; legacy flags retained', () => {
  assert.equal(parsePreparationArgs(args).apply, false);
  assert.deepEqual(parsePreparationArgs([...args, '--exclude-user-oid', alice, '--exclude-user-oid', owner]).excludeUserOids, [alice, owner]);
  assert.throws(() => parsePreparationArgs([...args, '--catalog-only']), /catalog-only/);
  assert.throws(() => parsePreparationArgs(args.map(value => value === '0' ? '1' : value)), /instance-id 0/);
  assert.throws(() => parsePreparationArgs([...args, '--dry-run', '--apply']), /mutually exclusive/);
  assert.throws(() => parsePreparationArgs([...args, '--exclude-user-oid', 'bad']), /object ID/);
  assert.throws(() => parsePreparationArgs([...args.slice(1), '--exclude-user-oid', alice]), /requires --creators-only/);
});

test('only explicit creators; OID/email dedup; pending UPN and OID-only shapes match runtime', async () => {
  const missingOid = 'cccccccc-cccc-cccc-cccc-cccccccccccc';
  const clients = fixture([' ALICE@example.com ', alice.toUpperCase(), 'alice@example.com', 'pending@example.com', missingOid]);
  const before = structuredClone([clients.legacy.entities, clients.config.entities]);
  const dry = await prepareRouting(clients, options());
  assert.equal(dry.rawEntries, 5);
  assert.equal(dry.normalizedEntries, 4);
  assert.equal(dry.duplicateEntries, 1);
  assert.equal(dry.deduplicatedCandidates, 1);
  assert.equal(dry.distinctCandidates, 3);
  assert.equal(dry.knownUsers, 3);
  assert.equal(dry.matchedKnownUsers, 1);
  assert.equal(dry.preassignable, 2);
  assert.equal(dry.pending, 1);
  assert.equal(dry.oidOnly, 1);
  assert.equal(dry.plannedRows, 4);
  assert.equal(clients.routes.writes, 0);
  const applied = await prepareRouting(clients, options(true));
  assert.equal(applied.inserted, 3);
  assert.equal(applied.insertedRows, 4);
  assert.equal(clients.routes.transactions[0].length, 2);
  assert.ok(!clients.routes.entities.some(row => row.rowKey === bob || row.rowKey === owner));
  const pending = await clients.routes.getEntity(tenant, key('pending@example.com'));
  assert.equal(pending.userOid, undefined);
  assert.equal(pending.displayName, undefined);
  assert.equal(pending.source, 'init');
  const store = new TableRoutingStore(tenant, clients.routes, clients.config, undefined);
  assert.equal((await store.getRouteRule(key('pending@example.com'))).instanceId, '0');
  assert.equal((await store.getRouteRule(alice)).source, 'init');
  assert.equal((await store.getRouteRule(missingOid)).userUpn, undefined);
  const rerun = await prepareRouting(clients, options(true));
  assert.equal(rerun.same0, 3);
  assert.equal(rerun.planned, 0);
  assert.equal(rerun.inserted, 0);
  assert.deepEqual([clients.legacy.entities, clients.config.entities], before);
});

test('existing 0 skipped, explicitly excluded owner 1 untouched; other nonzero stops all writes', async () => {
  const clients = fixture(['alice@example.com', 'owner@contoso.com', owner, 'pending@example.com']);
  clients.routes.entities.push(route(alice, { instanceId: '0' }), route(owner, { instanceId: '1' }));
  const before = structuredClone(clients.routes.entities);
  const opts = { ...options(true), excludeUserOids: [owner] };
  const result = await prepareRouting(clients, opts);
  assert.equal(result.excluded, 1);
  assert.equal(result.same0, 1);
  assert.equal(result.inserted, 1);
  assert.deepEqual(clients.routes.entities.slice(0, 2), before);
  const conflict = fixture(['alice@example.com', 'pending@example.com']);
  conflict.routes.entities.push(route(alice, { instanceId: '1' }));
  const stopped = await prepareRouting(conflict, options(true));
  assert.equal(stopped.conflicts.length, 1);
  assert.equal(conflict.routes.writes, 0);
  assert.equal((await prepareRouting(clients, options(true))).conflicts.length, 1, 'nonzero owner requires explicit exclusion');
});

test('no name matching or implicit administrators/bot owners', async () => {
  const clients = fixture(['new@example.com']);
  clients.legacy.entities[1].name = 'new@example.com';
  const result = await prepareRouting(clients, options(true));
  assert.equal(result.pending, 1);
  assert.equal(result.matchedKnownUsers, 0);
  assert.deepEqual(clients.routes.entities.map(row => row.rowKey), [key('new@example.com')]);
});

test('empty, malformed, wildcard and invalid creator source fail closed', async () => {
  for (const source of [[], ['*@example.com'], [''], ['name'], [42], [null], ['?@example.com']]) {
    const clients = fixture(source);
    await assert.rejects(prepareRouting(clients, options(true)));
    assert.equal(clients.routes.writes, 0);
  }
  for (const value of ['not-json', '{}', 'null']) {
    const clients = fixture();
    clients.legacy.entities[0].value = value;
    await assert.rejects(prepareRouting(clients, options(true)));
  }
  const clients = fixture();
  clients.legacy.entities.shift();
  await assert.rejects(prepareRouting(clients, options(true)), /missing/);
});

test('duplicate or ambiguous local identity rows fail before writes', async () => {
  for (const change of [
    clients => clients.legacy.entities.push({ ...clients.legacy.entities[1] }),
    clients => { clients.legacy.entities[2].upn = 'ALICE@example.com'; },
    clients => { clients.legacy.entities[1].oid = bob; },
  ]) {
    const clients = fixture();
    change(clients);
    await assert.rejects(prepareRouting(clients, options(true)), /binding/);
    assert.equal(clients.routes.writes, 0);
  }
});

test('manual rules, aliases, previous-UPN bindings and tombstones never resurrect or enrich', async () => {
  const cases = [
    [route(key('alice@example.com'), { userUpn: 'alice@example.com', instanceId: '0' })],
    [route(key('alice@example.com'), { userUpn: 'alice@example.com', userOid: alice })],
    [route(key('old@example.com'), { userUpn: 'old@example.com', userOid: alice })],
    [route(key('old@example.com'), { userUpn: 'old@example.com', verifiedUserOid: alice, deleted: true })],
    [route(alice, { deleted: true })],
    [route(key('alice@example.com'), { userUpn: 'alice@example.com', deleted: true })],
    [route(alice, { userUpn: 'old@example.com', instanceId: '0' })],
  ];
  for (const existing of cases) {
    const clients = fixture();
    clients.routes.entities.push(...existing);
    const before = structuredClone(clients.routes.entities);
    const result = await prepareRouting(clients, options(true));
    assert.equal(result.inserted, 0);
    assert.equal(result.conflicts.length, 0);
    assert.equal(result.same0 + result.tombstones + result.preservedBindings, 1);
    assert.deepEqual(clients.routes.entities, before);
  }
});

test('nonzero via manual UPN, previous UPN or bound alias stops canonical creation', async () => {
  const cases = [
    [route(key('alice@example.com'), { userUpn: 'alice@example.com', instanceId: '1' })],
    [route(key('old@example.com'), { userUpn: 'old@example.com', verifiedUserOid: alice, instanceId: '1' })],
    [route(key('alice@example.com'), { userUpn: 'alice@example.com', userOid: bob }), route(bob, { instanceId: '1' })],
    [route(bob, { userUpn: 'alice@example.com', instanceId: '1' })],
  ];
  for (const existing of cases) {
    const clients = fixture();
    clients.routes.entities.push(...existing);
    const result = await prepareRouting(clients, options(true));
    assert.equal(result.conflicts.length, 1);
    assert.equal(clients.routes.writes, 0);
  }
});

test('source/config/local-user/route changes before apply abort the complete plan', async () => {
  for (const change of [
    clients => { clients.legacy.entities[0].etag = 'changed'; },
    clients => { clients.legacy.entities[0].value = '["bob@example.com"]'; },
    clients => { clients.config.entities[0].etag = 'changed'; },
    clients => { clients.config.entities[1].etag = 'changed'; },
    clients => { clients.legacy.entities[1].upn = 'changed@example.com'; },
    clients => { clients.routes.entities.push(route(bob, { instanceId: '1' })); },
  ]) {
    const clients = fixture();
    const get = clients.legacy.getEntity.bind(clients.legacy);
    let reads = 0;
    clients.legacy.getEntity = async (...args) => {
      if (++reads === 2) change(clients);
      return get(...args);
    };
    const result = await prepareRouting(clients, options(true));
    assert.equal(result.conflicts.length, 1);
    assert.equal(clients.routes.writes, 0);
  }
});

test('enabled/default0 and matching existing catalog required; usable revisions required', async () => {
  for (const change of [
    clients => { clients.config.entities[0].enabled = false; },
    clients => { clients.config.entities[0].defaultInstanceId = '1'; },
    clients => { clients.config.entities[0].etag = '*'; },
    clients => { clients.config.entities.pop(); },
    clients => { clients.config.entities[1].baseUrl = 'https://other.example'; },
    clients => { clients.legacy.entities[0].etag = '*'; },
  ]) {
    const clients = fixture();
    change(clients);
    await assert.rejects(prepareRouting(clients, options(true)));
    assert.equal(clients.routes.writes, 0);
  }
});

test('atomic alias conflict leaves canonical absent and aborts remaining work, reporting partial progress', async () => {
  const clients = fixture(['first@example.com', 'alice@example.com', 'last@example.com']);
  clients.routes.beforeTransaction = actions => {
    if (actions.some(([, entity]) => entity.rowKey === alice)) {
      clients.routes.entities.push(route(key('alice@example.com'), { userUpn: 'alice@example.com', instanceId: '1' }));
    }
  };
  const result = await prepareRouting(clients, options(true));
  assert.equal(result.inserted, 1);
  assert.equal(result.insertedRows, 1);
  assert.equal(result.conflicts.length, 1);
  assert.ok(!clients.routes.entities.some(row => row.rowKey === alice || row.rowKey === key('last@example.com')));
  assert.equal((await clients.routes.getEntity(tenant, key('alice@example.com'))).instanceId, '1');
  assert.equal((await prepareRouting(clients, options())).conflicts.length, 1);
});

test('unexpected storage failure throws with partial count, never success fallback', async () => {
  const clients = fixture(['first@example.com', 'second@example.com']);
  clients.routes.beforeTransaction = () => {
    if (clients.routes.transactions.length) throw Object.assign(new Error('unavailable'), { statusCode: 503 });
  };
  await assert.rejects(prepareRouting(clients, options(true)), error => {
    assert.equal(error.statusCode, 503);
    assert.equal(error.backfillSummary.inserted, 1);
    assert.match(error.message, /1 confirmed inserts/);
    return true;
  });
});
