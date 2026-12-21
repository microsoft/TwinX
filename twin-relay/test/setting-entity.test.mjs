// Copyright (c) Microsoft Corporation.
// Licensed under the MIT License.

import assert from 'node:assert/strict';
import test from 'node:test';
import { TableBackend } from '../dist/registry/table-backend.js';
import { encodeSetting } from '../dist/registry/setting-entity.js';
import { openSettings } from '../dist/registry/settings.js';

const key = 'allowed_creators';
const bytes = (value) => Buffer.byteLength(JSON.stringify(value), 'utf16le');
const sizedList = (size) => ['x'.repeat(size / 2 - 4)];
const largeList = Array.from({ length: 1544 }, (_, i) => `user${String(i).padStart(4, '0')}@example.invalid`);

function fixture() {
  const rows = new Map(), reads = [], writes = [];
  const backend = new TableBackend({ endpoint: 'https://fixture.table.core.windows.net', tableName: 'registry' });
  const client = {
    async getEntity(pk, rk) {
      assert.equal(pk, 'setting');
      reads.push(rk);
      if (!rows.has(rk)) throw Object.assign(new Error('missing'), { statusCode: 404 });
      return structuredClone(rows.get(rk));
    },
    async upsertEntity(entity, mode) {
      assert.equal(mode, 'Replace');
      assert.equal(entity.partitionKey, 'setting');
      writes.push(structuredClone(entity));
      rows.set(entity.rowKey, structuredClone(entity));
    },
  };
  backend.client = client;
  return { backend, rows, reads, writes, client };
}

for (const size of [32766, 32768, 32770]) {
  test(`serialized JSON at ${size} UTF-16 bytes uses the exact threshold`, async () => {
    const { backend, rows, reads, writes } = fixture();
    const value = sizedList(size);
    assert.equal(bytes(value), size);
    await backend.saveSetting(key, value);
    const row = rows.get(key);
    if (size <= 32768) {
      assert.deepEqual(row, { partitionKey: 'setting', rowKey: key, value: JSON.stringify(value) });
    } else {
      assert.equal(row.formatVersion, 2);
      assert.equal(row.chunkCount, 2);
      assert.equal(Buffer.byteLength(row.value0, 'utf16le'), 32768);
      assert.equal(Buffer.byteLength(row.value1, 'utf16le'), 2);
      assert.equal(Object.hasOwn(row, 'value'), false);
    }
    assert.deepEqual(await backend.loadSetting(key), value);
    assert.deepEqual(reads, [key]);
    assert.equal(writes.length, 1);
  });
}

test('1544 entries exceed the old 64 KiB limit, round-trip all shared keys and reload a new settings store', async () => {
  assert.equal(bytes(largeList), 83378);
  assert.ok(bytes(largeList) > 65536);
  const { backend, rows, reads, writes } = fixture();
  for (const setting of [key, 'admin_list', 'network_users']) {
    await backend.saveSetting(setting, largeList);
    assert.equal(rows.get(setting).chunkCount, 3);
    assert.deepEqual(await backend.loadSetting(setting), largeList);
  }
  assert.equal(reads.length, 3);
  assert.equal(writes.length, 3);
  const settings = await openSettings(backend, []);
  assert.deepEqual(settings.get().allowedCreators, largeList);
  assert.deepEqual(settings.get().dbAdmins, largeList);
  assert.deepEqual(settings.get().networkUsers, largeList);
});

test('growth and shrink use one Replace each, removing obsolete properties including the marker', async () => {
  const { backend, rows, reads, writes } = fixture();
  for (const size of [100, 100000, 32770, 32768]) {
    await backend.saveSetting(key, sizedList(size));
    const row = rows.get(key);
    const expected = size > 32768
      ? ['partitionKey', 'rowKey', 'formatVersion', 'chunkCount',
        ...Array.from({ length: Math.ceil(size / 32768) }, (_, i) => `value${i}`)]
      : ['partitionKey', 'rowKey', 'value'];
    assert.deepEqual(Object.keys(row).sort(), expected.sort());
    assert.deepEqual(await backend.loadSetting(key), sizedList(size));
  }
  assert.equal(reads.length, 4, 'saves require no extra read');
  assert.equal(writes.length, 4);
});

test('creator append grows 1055 to 1544 entries and a fresh backend recovers the full list', async () => {
  const { backend, rows, client, writes } = fixture();
  const initial = largeList.slice(0, 1055);
  assert.equal(bytes(initial), 56972);
  rows.set(key, { partitionKey: 'setting', rowKey: key, value: JSON.stringify(initial) });
  const settings = await openSettings(backend, []);
  const result = await settings.addAllowedCreators(largeList.slice(1055));
  assert.equal(result.added.length, 489);
  assert.deepEqual(settings.get().allowedCreators, largeList);
  assert.equal(writes.length, 1);
  assert.equal(rows.get(key).chunkCount, 3);
  const fresh = new TableBackend({ endpoint: 'https://fixture.table.core.windows.net', tableName: 'registry' });
  fresh.client = client;
  assert.deepEqual((await openSettings(fresh, [])).get().allowedCreators, largeList);
});

test('Unicode boundary never splits a surrogate pair, and escaped lone surrogates round-trip', async () => {
  const { backend, rows } = fixture();
  const value = ['x'.repeat(16381) + '\uD83D\uDE00' + '\uD800' + '"\\\n'];
  await backend.saveSetting(key, value);
  const row = rows.get(key);
  assert.equal(row.chunkCount, 2);
  assert.equal(Buffer.byteLength(row.value0, 'utf16le'), 32766);
  assert.ok(row.value1.startsWith('\uD83D\uDE00'));
  for (let i = 0; i < row.chunkCount; i++) {
    assert.ok(Buffer.byteLength(row[`value${i}`], 'utf16le') <= 32768);
  }
  assert.deepEqual(await backend.loadSetting(key), value);
});

test('missing and legacy rows preserve compatibility, including old unchunked large values', async () => {
  const { backend, rows, client } = fixture();
  assert.deepEqual(await backend.loadSetting(key), []);
  for (const [row, expected] of [
    [{}, []], [{ value: 1 }, []], [{ value: '{' }, []],
    [{ value: '{}' }, []], [{ value: 'null' }, []],
    [{ value: '[1,null,"ok"]' }, ['1', 'null', 'ok']],
    [{ value: '[]' }, []],
    [{ value: JSON.stringify(sizedList(52452)) }, sizedList(52452)],
  ]) {
    rows.set(key, row);
    assert.deepEqual(await backend.loadSetting(key), expected);
  }
  client.getEntity = async () => { throw Object.assign(new Error('unavailable'), { statusCode: 503 }); };
  await assert.rejects(backend.loadSetting(key), /unavailable/);
});

test('malformed v2 rows reject without returning partial or legacy access', async () => {
  const { backend, rows } = fixture();
  const valid = { formatVersion: 2, chunkCount: 1, value0: '["owner@example.invalid"]' };
  const badRows = [
    { chunkCount: 1, value0: '["owner@example.invalid"]' },
    { value0: '["owner@example.invalid"]' },
    ...[1, 3, '2', null, undefined].map(formatVersion => ({ ...valid, formatVersion, value: '["fallback"]' })),
    ...[0, -1, 1.5, 251, Number.MAX_SAFE_INTEGER, NaN, '1', null, undefined]
      .map(chunkCount => ({ ...valid, chunkCount })),
    { ...valid, chunkCount: 2 },
    { ...valid, value1: '[]' },
    { ...valid, value01: '[]' },
    { ...valid, value: '["fallback"]' },
    ...[undefined, null, 7, '', 'x'.repeat(16385), '{', '{}', 'null', '["ok",7]', '["ok",null]']
      .map(value0 => ({ ...valid, value0 })),
    { formatVersion: 2, chunkCount: 2, value0: '["\uD83D', value1: '\uDE00"]' },
  ];
  for (const row of badRows) {
    rows.set(key, row);
    await assert.rejects(backend.loadSetting(key), /Invalid setting allowed_creators/);
  }
});

test('corrupt creator/admin v2 aborts initialization, never seeds bootstrap over a corrupt creator row', async () => {
  for (const setting of [key, 'admin_list']) {
    const { backend, rows, writes } = fixture();
    rows.set(setting, { formatVersion: 2, chunkCount: 2, value0: '["partial"]' });
    await assert.rejects(openSettings(backend, ['bootstrap@example.invalid']), /Invalid setting/);
    assert.equal(writes.length, 0);
  }
});

test('entity budget includes overhead and rejects before write; oversized v2 reads also reject', async () => {
  const { backend, rows, writes } = fixture();
  await backend.saveSetting(key, sizedList(1024 * 1024 - 32 * 1024));
  assert.equal(rows.get(key).chunkCount, 31);
  const before = structuredClone(rows.get(key));
  for (const size of [1024 * 1024 - 16 * 1024, 1024 * 1024, 251 * 32768]) {
    const value = sizedList(size);
    assert.equal(bytes(value), size);
    await assert.rejects(backend.saveSetting(key, value), /entity budget/);
    assert.deepEqual(rows.get(key), before);
  }
  assert.equal(writes.length, 1);
  rows.set(key, {
    formatVersion: 2, chunkCount: 32,
    ...Object.fromEntries(Array.from({ length: 32 }, (_, i) => [`value${i}`, 'x'.repeat(16384)])),
  });
  await assert.rejects(backend.loadSetting(key), /entity budget/);
});

test('budget and storage failures leave every cached setting unchanged, including creator append', async () => {
  const { backend, rows, client } = fixture();
  for (const setting of [key, 'admin_list', 'network_users']) {
    rows.set(setting, encodeSetting(setting, ['owner@example.invalid']));
  }
  const settings = await openSettings(backend, []);
  const before = settings.get();
  for (const failure of ['budget', 'storage']) {
    const value = failure === 'budget' ? sizedList(1024 * 1024) : largeList;
    if (failure === 'storage') client.upsertEntity = async () => { throw new Error('storage unavailable'); };
    for (const method of ['setAllowedCreators', 'addAllowedCreators', 'setDbAdmins', 'setNetworkUsers']) {
      await assert.rejects(settings[method](value), /entity budget|storage unavailable/);
      assert.deepEqual(settings.get(), before);
    }
  }
});
