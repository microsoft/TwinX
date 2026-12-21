// Copyright (c) Microsoft Corporation.
// Licensed under the MIT License.

import assert from 'node:assert/strict';
import { mkdir, readFile, rm, writeFile } from 'node:fs/promises';
import { randomUUID } from 'node:crypto';
import { join } from 'node:path';
import test from 'node:test';
import { AdminSettingsStore, normalizePresenceRetention } from '../dist/portal/admin-settings.js';

const defaults = { retentionDays: 7, maxRecordsPerBot: 100 };
const base = { botOfflineAutoReply: 'Keep this text.', presenceNotificationsEnabled: true };

test('retention validates strict numeric bounds', () => {
  for (const field of ['retentionDays', 'maxRecordsPerBot']) {
    for (const value of [NaN, Infinity, -Infinity, 0, -1, 1.5, '7', null, true, field === 'retentionDays' ? 366 : 10001]) {
      assert.throws(() => normalizePresenceRetention({ ...defaults, [field]: value }), /integer/);
    }
  }
  for (const value of [null, [], {}]) {
    assert.throws(() => normalizePresenceRetention(value), /Presence retention/);
  }
  assert.deepEqual(normalizePresenceRetention({ retentionDays: 365, maxRecordsPerBot: 10000 }), { retentionDays: 365, maxRecordsPerBot: 10000 });
});

for (const backend of ['local', 'table']) {
  test(`${backend}: defaults, both limits, fresh reads, partial updates and revisions`, async (t) => {
    let open;
    let raw;
    const legacy = { ...base };
    if (backend === 'local') {
      const dir = join(process.cwd(), `.presence-retention-${randomUUID()}`);
      await mkdir(dir);
      t.after(() => rm(dir, { recursive: true, force: true }));
      const path = join(dir, 'admin-settings.json');
      await writeFile(path, JSON.stringify({ version: 1, revision: 1, ...legacy }));
      open = () => AdminSettingsStore.local(join(dir, 'settings.json'));
      raw = async () => JSON.parse(await readFile(path, 'utf8'));
    } else {
      let entity = { ...legacy, etag: '1' };
      const table = {
        getEntity: async partition => partition === 'manifestTemplates'
          ? { activeVersionId: 'v-1.2.1', etag: 'm1' } : structuredClone(entity),
        updateEntity: async (next, mode, options) => {
          assert.equal(mode, 'Replace');
          if (options.etag !== entity.etag) throw Object.assign(new Error('conflict'), { statusCode: 412 });
          entity = { ...next, etag: String(Number(entity.etag) + 1) };
          return { etag: entity.etag };
        },
      };
      open = () => new AdminSettingsStore({ table });
      raw = async () => entity;
    }
    const store = open();
    await store.init();
    const observer = open();
    await observer.init();
    assert.deepEqual(store.getCached().presenceRetention, defaults);
    for (const policy of [{ retentionDays: 14, maxRecordsPerBot: 3 }, { retentionDays: 30, maxRecordsPerBot: 200 }]) {
      const before = store.getCached();
      const saved = await store.update({ ...base, presenceRetention: policy }, before.revision);
      assert.notEqual(saved.revision, before.revision);
      assert.deepEqual(await observer.readPresenceRetention(), policy);
      assert.deepEqual(observer.getCached().presenceRetention, defaults);
      const fields = await raw();
      assert.equal(fields.presenceRetentionDays, policy.retentionDays);
      assert.equal(fields.presenceMaxRecordsPerBot, policy.maxRecordsPerBot);
      assert.equal(fields.presenceRetention, undefined);
      const oldWriter = await store.update({
        botOfflineAutoReply: base.botOfflineAutoReply,
      }, saved.revision);
      assert.deepEqual(oldWriter.presenceRetention, policy);
      assert.equal(oldWriter.presenceNotificationsEnabled, true);
      assert.equal(oldWriter.botOfflineAutoReply, base.botOfflineAutoReply);
      oldWriter.presenceRetention.retentionDays = 99;
      assert.deepEqual(store.getCached().presenceRetention, policy);
      await assert.rejects(store.update({ ...base, presenceRetention: { ...policy, maxRecordsPerBot: NaN } }, oldWriter.revision), /integer/);
      await assert.rejects(store.update(base, before.revision), /changed elsewhere/);
      assert.deepEqual(await store.readPresenceRetention(), policy);
    }
    let current = store.getCached();
    current = await observer.update({ ...base, presenceRetention: { retentionDays: 20 } }, current.revision);
    assert.deepEqual(current.presenceRetention, { retentionDays: 20, maxRecordsPerBot: 200 });
    current = await store.update({ ...base, presenceRetention: { maxRecordsPerBot: 12 } }, current.revision);
    assert.deepEqual(current.presenceRetention, { retentionDays: 20, maxRecordsPerBot: 12 });
    await assert.rejects(store.update({ ...base, presenceRetention: null }, current.revision), /Presence retention/);
  });
}
