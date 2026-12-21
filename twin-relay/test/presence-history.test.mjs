// Copyright (c) Microsoft Corporation.
// Licensed under the MIT License.

import assert from 'node:assert/strict';
import { mkdtemp, readFile, rm, writeFile } from 'node:fs/promises';
import { join } from 'node:path';
import test from 'node:test';
import { TableClient, TableServiceClient } from '@azure/data-tables';
import { createHttpHeaders } from '@azure/core-rest-pipeline';
import {
  JsonPresenceHistoryStore, TablePresenceHistoryStore, openPresenceHistory,
} from '../dist/registry/presence-history.js';

const NOW = 1_800_000_000_000;
const DAY = 86_400_000;
const retention = { retentionDays: 7, maxRecordsPerBot: 100 };
const event = (id, botAppId = 'bot-a', confirmedAt = NOW - DAY) => ({
  id: String(id), botAppId, confirmedAt, state: 'online', previousState: 'offline',
});
const key = row => `${row.partitionKey}\0${row.rowKey}`;
const compare = (a, b) => key(a) < key(b) ? -1 : key(a) > key(b) ? 1 : 0;

test('actual SDK Date deserialization preserves concurrent-arrival millisecond precision', async t => {
  const started = NOW + 500;
  t.mock.method(Date, 'now', () => started);
  const entity = (id, confirmedAt, storedAt) => ({
    PartitionKey: 'bot-a',
    RowKey: `${String(Number.MAX_SAFE_INTEGER - confirmedAt).padStart(16, '0')}_${id}`,
    id, confirmedAt, state: 'online', previousState: 'offline',
    Timestamp: new Date(storedAt).toISOString(),
    'Timestamp@odata.type': 'Edm.DateTime',
    'odata.etag': `W/"${id}"`,
  });
  const rows = [
    entity('existing', started - 100, started - 1000),
    entity('concurrent', started - 200, started + 100),
  ];
  const deletes = [];
  const client = new TableClient('https://unused.table.core.windows.net', 'presenceevents', {
    httpClient: {
      async sendRequest(request) {
        if (request.method === 'DELETE') {
          deletes.push(request.url);
          return { request, status: 204, headers: createHttpHeaders() };
        }
        assert.equal(request.method, 'GET');
        return {
          request, status: 200,
          headers: createHttpHeaders({ 'content-type': 'application/json' }),
          bodyAsText: JSON.stringify({ value: rows }),
        };
      },
    },
  });
  const result = await new TablePresenceHistoryStore(client).prune({ retentionDays: 7, maxRecordsPerBot: 1 });
  assert.deepEqual(result, { deleted: 0, hasMore: false });
  assert.deepEqual(deletes, []);
});

class FakeTable {
  entries = new Map();
  queries = [];
  pages = 0;
  fetched = 0;
  deleted = [];
  clock = NOW - 1;
  revision = 0;
  pageLimit = 73;
  failDelete;
  beforeDelete;
  async createEntity(entity) {
    if (this.entries.has(key(entity))) throw Object.assign(new Error('exists'), { statusCode: 409 });
    this.entries.set(key(entity), {
      ...entity, timestamp: new Date(this.clock).toISOString(), etag: `e${++this.revision}`,
    });
  }
  async getEntity(partitionKey, rowKey) {
    const row = this.entries.get(key({ partitionKey, rowKey }));
    if (!row) throw Object.assign(new Error('not found'), { statusCode: 404 });
    return structuredClone(row);
  }
  async deleteEntity(partitionKey, rowKey, options) {
    if (this.failDelete) throw this.failDelete;
    await this.beforeDelete?.();
    const id = key({ partitionKey, rowKey });
    const row = this.entries.get(id);
    if (!row) throw Object.assign(new Error('missing'), { statusCode: 404 });
    assert.ok(options.etag, 'deletion must protect the exact scanned entity');
    if (row.etag !== options.etag) throw Object.assign(new Error('changed'), { statusCode: 412 });
    this.entries.delete(id);
    this.deleted.push(id);
  }
  listEntities({ queryOptions: { filter } }) {
    this.queries.push(filter);
    const table = this;
    const partition = /PartitionKey eq '([^']+)'/.exec(filter ?? '')?.[1];
    const rowKey = /RowKey gt '([^']+)'/.exec(filter ?? '')?.[1];
    const global = /PartitionKey gt /.test(filter ?? '');
    return {
      async *byPage({ maxPageSize }) {
        const selected = [...table.entries.values()].sort(compare).filter(row => {
          if (global) return row.partitionKey > partition || (row.partitionKey === partition && row.rowKey > rowKey);
          return (!partition || row.partitionKey === partition) && (!rowKey || row.rowKey > rowKey);
        });
        const size = Math.min(table.pageLimit, maxPageSize);
        for (let start = 0; start < selected.length; start += size) {
          const page = selected.slice(start, start + size).map(row => structuredClone(row));
          table.pages++;
          table.fetched += page.length;
          yield page;
        }
      },
    };
  }
}

async function stores(t) {
  const dir = await mkdtemp(join(process.cwd(), '.test-presence-history-'));
  t.after(() => rm(dir, { recursive: true, force: true }));
  const path = join(dir, 'history.json');
  const table = new FakeTable();
  return { path, table, stores: [new JsonPresenceHistoryStore(path), new TablePresenceHistoryStore(table)] };
}

async function all(store, botAppId, limit = 100) {
  const events = [];
  let cursor;
  do {
    const page = await store.list(botAppId, { limit, cursor });
    events.push(...page.events);
    cursor = page.cursor;
  } while (cursor);
  return events;
}

async function sweep(store) {
  let deleted = 0, passes = 0, result;
  do {
    result = await store.prune(retention);
    assert.ok(result.deleted <= 100);
    deleted += result.deleted;
    assert.ok(++passes < 100, 'retention must reach the end');
  } while (result.hasMore);
  return { deleted, passes };
}

test('JSON and Table history are idempotent, immutable, ordered and cursor scoped', async t => {
  const { path, stores: backends } = await stores(t);
  for (const store of backends) {
    const rows = [event('z'), event('a'), event('new', 'bot-a', NOW), event('other', 'bot-b')];
    for (const row of rows) await store.append(row);
    await Promise.all([store.append(rows[0]), store.append(rows[0])]);
    await assert.rejects(store.append({ ...rows[0], state: 'offline' }), /ID conflict/);
    assert.deepEqual((await all(store, 'bot-a', 1)).map(row => row.id), ['new', 'a', 'z']);
    assert.deepEqual(await all(store, 'bot-b'), [rows[3]]);
    const first = await store.list('bot-a', { limit: 1 });
    await assert.rejects(store.list('bot-b', { limit: 1, cursor: first.cursor }), /cursor/);
    await assert.rejects(store.list('bot-a', { limit: 2, cursor: first.cursor }), /cursor/);
    await assert.rejects(store.list('bot-a', { limit: 1, cursor: `${first.cursor}x` }), /cursor/);
    await assert.rejects(store.list('bot-a', { limit: 1, cursor: 'x'.repeat(2049) }), /cursor/);
    await assert.rejects(store.list("bot' or true", { limit: 1 }), /bot ID/);
    await assert.rejects(store.list('bot-a', { limit: 101 }), /limit/);
    for (const bad of [{ id: undefined }, { botAppId: undefined }, { confirmedAt: NaN }, { confirmedAt: -1 }, { id: 'x/y' }]) {
      await assert.rejects(store.append({ ...event('bad'), ...bad }), /Invalid/);
    }
  }
  assert.deepEqual((await all(new JsonPresenceHistoryStore(path), 'bot-a')).map(row => row.id), ['new', 'a', 'z']);
});

test('seven-day cleanup deletes strictly older rows, retains boundary and new backdated arrivals', async t => {
  const { table, stores: backends } = await stores(t);
  t.mock.method(Date, 'now', () => NOW - 1);
  for (const store of backends) {
    await store.append(event('old', 'inactive', NOW - 7 * DAY - 1));
    await store.append(event('boundary', 'inactive', NOW - 7 * DAY));
    await store.append(event('recent', 'inactive', NOW - 7 * DAY + 1));
  }
  t.mock.method(Date, 'now', () => NOW);
  table.clock = NOW;
  for (const store of backends) {
    await store.append(event('arrived-now', 'inactive', NOW - 8 * DAY));
    assert.deepEqual(await store.prune(retention), { deleted: 1, hasMore: false });
    assert.deepEqual((await all(store, 'inactive')).map(row => row.id), ['recent', 'boundary', 'arrived-now']);
  }
  t.mock.method(Date, 'now', () => NOW + 1);
  for (const store of backends) assert.equal((await store.prune(retention)).deleted, 2);
});

test('one policy simultaneously removes age violations below the cap and excess rows within the age window', async t => {
  const { stores: backends } = await stores(t);
  t.mock.method(Date, 'now', () => NOW - 1);
  for (const store of backends) {
    await store.append(event('recent', 'age-limited'));
    await store.append(event('expired', 'age-limited', NOW - 8 * DAY));
    for (const id of ['z', 'b', 'a']) await store.append(event(id, 'count-limited'));
  }
  t.mock.method(Date, 'now', () => NOW);
  for (const store of backends) {
    assert.deepEqual(await store.prune({ retentionDays: 7, maxRecordsPerBot: 2 }), { deleted: 2, hasMore: false });
    assert.deepEqual((await all(store, 'age-limited')).map(row => row.id), ['recent']);
    assert.deepEqual((await all(store, 'count-limited')).map(row => row.id), ['a', 'b']);
  }
});

test('count 100 is per bot, reaches inactive bots across Azure pages, and each pass is bounded', async t => {
  const { table, stores: backends } = await stores(t);
  t.mock.method(Date, 'now', () => NOW - 1);
  for (const store of backends) {
    for (const bot of ['active', 'inactive', 'zz-inactive']) {
      for (let i = 0; i < 320; i++) await store.append(event(`e${i}`, bot, NOW - 1000 - i));
    }
  }
  t.mock.method(Date, 'now', () => NOW);
  for (const store of backends) {
    let total = 0, passes = 0, result;
    do {
      const fetched = table.fetched;
      result = await store.prune(retention);
      assert.ok(result.deleted <= 100);
      assert.ok(table.fetched - fetched < 600, '500 processed rows plus at most one partial 100-row page');
      total += result.deleted;
      assert.ok(++passes < 30);
    } while (result.hasMore);
    assert.equal(total, 660);
    for (const bot of ['active', 'inactive', 'zz-inactive']) {
      assert.deepEqual((await all(store, bot)).map(row => row.id), Array.from({ length: 100 }, (_, i) => `e${i}`));
    }
  }
  assert.ok(table.pages > 10);
  const queriesBefore = table.queries.length;
  await all(backends[1], 'inactive', 40);
  assert.ok(table.queries.slice(queriesBefore).every(filter => filter.startsWith("PartitionKey eq 'inactive'")));
});

test('scan-only passes resume beyond 500 retained rows and policy changes reset progress', async t => {
  t.mock.method(Date, 'now', () => NOW);
  const table = new FakeTable();
  const store = new TablePresenceHistoryStore(table);
  for (let i = 0; i < 610; i++) await store.append(event(`e${i}`, 'active', NOW - i - 1));
  for (let i = 0; i < 105; i++) await store.append(event(`e${i}`, 'inactive', NOW - i - 1));
  const large = { ...retention, maxRecordsPerBot: 600 };
  assert.deepEqual(await store.prune(large), { deleted: 0, hasMore: true });
  assert.ok(table.fetched < 600);
  assert.deepEqual(await store.prune(large), { deleted: 10, hasMore: false });
  assert.equal((await all(store, 'inactive')).length, 105);
  await store.prune(large);
  const cleaned = await sweep(store);
  assert.equal(cleaned.deleted, 505);
  assert.equal((await all(store, 'active')).length, 100);
  assert.equal((await all(store, 'inactive')).length, 100);
});

test('both independent retention bounds match the admin contract', async t => {
  const { stores: backends } = await stores(t);
  for (const store of backends) {
    for (const bad of [
      { retentionDays: 0 }, { retentionDays: 366 }, { maxRecordsPerBot: 0 }, { maxRecordsPerBot: 10001 },
      { retentionDays: 1.5 }, { maxRecordsPerBot: NaN }, { retentionDays: undefined }, { maxRecordsPerBot: undefined },
    ]) {
      await assert.rejects(store.prune({ ...retention, ...bad }), /Invalid presence retention/);
    }
    assert.deepEqual(await store.prune({ retentionDays: 365, maxRecordsPerBot: 10000 }), { deleted: 0, hasMore: false });
  }
});

test('retention ignores concurrent arrivals and ETag replacements; errors propagate and retry', async t => {
  t.mock.method(Date, 'now', () => NOW);
  const table = new FakeTable();
  const store = new TablePresenceHistoryStore(table);
  for (let i = 0; i < 350; i++) await store.append(event(`e${i}`, 'bot-a', NOW - i - 1));
  assert.equal((await store.prune(retention)).deleted, 100);
  table.clock = NOW + 1;
  await store.append(event('new-backdated', 'bot-a', NOW - 100_000));
  await store.append(event('new-current', 'bot-a', NOW + 1));
  const failure = new Error('delete unavailable');
  table.failDelete = failure;
  await assert.rejects(store.prune(retention), failure);
  table.failDelete = undefined;
  await sweep(store);
  const remaining = await all(store, 'bot-a');
  assert.equal(remaining.length, 102);
  assert.ok(remaining.some(row => row.id === 'new-backdated'));

  table.clock = NOW - 1;
  await store.append(event('old-replaced', 'bot-b', NOW - 8 * DAY));
  table.beforeDelete = () => {
    const row = [...table.entries.values()].find(row => row.id === 'old-replaced');
    if (row) row.etag = 'replacement';
    table.beforeDelete = undefined;
  };
  await store.prune(retention);
  assert.equal((await all(store, 'bot-b')).length, 1);
  table.createEntity = async () => { throw new Error('append unavailable'); };
  await assert.rejects(store.append(event('fail')), /append unavailable/);
  table.listEntities = () => { throw new Error('read unavailable'); };
  await assert.rejects(store.list('bot-a', { limit: 10 }), /read unavailable/);
  await assert.rejects(store.prune(retention), /read unavailable/);
});

test('local write failure does not corrupt its cache, unrelated JSON, or future appends', async t => {
  const { path } = await stores(t);
  const store = new JsonPresenceHistoryStore(path);
  const baseline = join(path, '..', 'registry.json');
  await writeFile(baseline, '{"baseline":"untouched"}');
  await store.append(event('first'));
  // A directory at the staging path forces a genuine filesystem write failure.
  const { mkdir } = await import('node:fs/promises');
  await mkdir(`${path}.tmp`);
  await assert.rejects(store.append(event('failed')));
  assert.deepEqual((await all(store, 'bot-a')).map(row => row.id), ['first']);
  await rm(`${path}.tmp`, { recursive: true });
  await store.append(event('later'));
  assert.equal((await all(new JsonPresenceHistoryStore(path), 'bot-a')).length, 2);
  assert.equal(await readFile(baseline, 'utf8'), '{"baseline":"untouched"}');
  await writeFile(path, '{broken');
  await assert.rejects(new JsonPresenceHistoryStore(path).list('bot-a', { limit: 10 }));
});

test('open uses isolated table names and AAD endpoint conventions without live I/O', async t => {
  const names = [];
  t.mock.method(TableServiceClient.prototype, 'createTable', async name => { names.push(name); });
  t.mock.method(TableClient.prototype, 'createEntity', async function () { names.push(this.tableName); });
  const old = { ...process.env };
  t.after(() => {
    for (const name of ['TWIN_INSTANCE_ID', 'TWIN_REGISTRY_BACKEND', 'TWIN_TABLE_ENDPOINT', 'TWIN_RELAY_PRESENCE_HISTORY_PATH']) {
      if (old[name] === undefined) delete process.env[name];
      else process.env[name] = old[name];
    }
  });
  process.env.TWIN_REGISTRY_BACKEND = 'table';
  process.env.TWIN_TABLE_ENDPOINT = 'https://unused.table.core.windows.net/';
  for (const instance of ['0', '1', '27']) {
    process.env.TWIN_INSTANCE_ID = instance;
    await (await openPresenceHistory()).append(event('once'));
  }
  assert.deepEqual(names, ['presenceevents', 'presenceevents', 'presenceeventsI1', 'presenceeventsI1', 'presenceeventsI27', 'presenceeventsI27']);
  process.env.TWIN_REGISTRY_BACKEND = 'json';
  await assert.rejects(openPresenceHistory(), /Nonzero/);
  process.env.TWIN_INSTANCE_ID = '0';
  const { path } = await stores(t);
  process.env.TWIN_RELAY_PRESENCE_HISTORY_PATH = path;
  await (await openPresenceHistory()).append(event('local'));
  assert.equal((await all(new JsonPresenceHistoryStore(path), 'bot-a')).length, 1);
  process.env.TWIN_REGISTRY_BACKEND = 'table';
  delete process.env.TWIN_TABLE_ENDPOINT;
  await assert.rejects(openPresenceHistory(), /unset/);
  process.env.TWIN_TABLE_ENDPOINT = 'https://unused.table.core.windows.net';
  t.mock.method(TableServiceClient.prototype, 'createTable', async () => { throw new Error('permission denied'); });
  await assert.rejects(openPresenceHistory(), /create presenceevents table failed: permission denied/);
  t.mock.method(TableServiceClient.prototype, 'createTable', async () => {
    throw Object.assign(new Error('already exists'), { code: 'TableAlreadyExists' });
  });
  await openPresenceHistory();
});
