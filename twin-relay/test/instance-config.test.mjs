// Copyright (c) Microsoft Corporation.
// Licensed under the MIT License.

import assert from 'node:assert/strict';
import test from 'node:test';
import { getInstanceId, instanceTableName } from '../dist/shared/instance-config.js';
import { migrateJsonToTableIfNeeded, openRegistryBackend } from '../dist/registry/boot.js';
import { TableConversationRefsStore, openConversationRefsStore } from '../dist/relay/refs-store.js';
import { AdminSettingsStore } from '../dist/portal/admin-settings.js';
import { TableClient, TableServiceClient } from '@azure/data-tables';

test('instance zero preserves all legacy names, including a custom registry base', () => {
  for (const env of [{}, { TWIN_INSTANCE_ID: '' }, { TWIN_INSTANCE_ID: '0' }]) {
    assert.equal(getInstanceId(env), '0');
    for (const base of ['registry', 'customRegistry7', 'adminsettings', 'conversationrefs']) {
      assert.equal(instanceTableName(base, env), base);
    }
  }
  for (const id of ['1', '12', '9007199254740993']) {
    assert.equal(getInstanceId({ TWIN_INSTANCE_ID: id }), id);
    assert.equal(instanceTableName('registry', { TWIN_INSTANCE_ID: id }), `registryI${id}`);
  }
});

test('instance IDs are canonical and final Azure Table names are bounded', () => {
  for (const id of ['00', '01', '-1', '1.0', '1e2', '+1', ' 1', '1 ', 'abc', '１']) {
    assert.throws(() => getInstanceId({ TWIN_INSTANCE_ID: id }), /TWIN_INSTANCE_ID/);
  }
  for (const base of ['', 'a-b', '1registry', 'ab', 'a'.repeat(64)]) {
    assert.throws(() => instanceTableName(base, {}), /Azure Table/);
  }
  assert.equal(instanceTableName('a'.repeat(61), { TWIN_INSTANCE_ID: '1' }).length, 63);
  assert.throws(() => instanceTableName('a'.repeat(62), { TWIN_INSTANCE_ID: '1' }), /Azure Table/);
  assert.throws(() => instanceTableName('registry', { TWIN_INSTANCE_ID: '9'.repeat(64) }), /Azure Table/);
});

test('nonzero instances cannot import legacy registry, settings, or conversation refs', async (t) => {
  const old = process.env.TWIN_INSTANCE_ID;
  const backend = process.env.TWIN_REGISTRY_BACKEND;
  t.after(() => {
    if (old === undefined) delete process.env.TWIN_INSTANCE_ID;
    else process.env.TWIN_INSTANCE_ID = old;
    if (backend === undefined) delete process.env.TWIN_REGISTRY_BACKEND;
    else process.env.TWIN_REGISTRY_BACKEND = backend;
  });

  process.env.TWIN_INSTANCE_ID = '1';
  process.env.TWIN_REGISTRY_BACKEND = 'json';
  const unreachable = () => { throw new Error('legacy must not be accessed'); };
  await migrateJsonToTableIfNeeded(new Proxy({}, { get: unreachable }), {});
  const client = {
    async *listEntities() {},
    getEntity: unreachable, upsertEntity: unreachable, submitTransaction: unreachable,
  };
  const loaded = await new TableConversationRefsStore(client, 'does-not-exist').load();
  assert.equal(loaded.refs.size, 0);
  assert.equal(loaded.imported, 0);
  const store = AdminSettingsStore.table('https://example.table.core.windows.net');
  assert.equal(store.describe(), 'table:adminsettingsI1');
  store.tableService = null;
  store.readPersisted = async () => null;
  store.createInitial = async input => ({ ...input, revision: 'test' });
  store.manifestVersions.init = async () => {};
  await store.init();
  assert.ok(store.getCached().botOfflineAutoReply);
  await assert.rejects(openRegistryBackend({}), /requires the Table backend/);
  await assert.rejects(openConversationRefsStore(), /requires the Table backend/);
});
