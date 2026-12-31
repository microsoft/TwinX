// Copyright (c) Microsoft Corporation.
// Licensed under the MIT License.

import assert from 'node:assert/strict';
import { mkdtemp, readFile, rm, writeFile } from 'node:fs/promises';
import { join } from 'node:path';
import test from 'node:test';

import { AdminSettingsConflictError, AdminSettingsStore } from '../dist/portal/admin-settings.js';
import { BotRevisionConflictError, BotsRepo } from '../dist/registry/bots-repo.js';
import { JsonBackend } from '../dist/registry/json-backend.js';
import { TableBackend } from '../dist/registry/table-backend.js';

const legacyBot = {
  ownerOid: 'owner', ownerUpn: 'owner@example.test', ownerDisplayName: 'Owner',
  botAppId: 'bot', uamiName: 'uami', uamiResourceId: 'resource',
  azureBotName: 'azure-bot', displayName: 'Bot', manifestId: 'manifest',
  iconColor: null, iconOutline: null, status: 'active', createdAt: 1, updatedAt: 1,
};

async function local(t) {
  const dir = await mkdtemp(join(process.cwd(), '.presence-test-'));
  t.after(() => rm(dir, { recursive: true, force: true }));
  return { dir, settingsPath: join(dir, 'portal-settings.json'), botsPath: join(dir, 'registry.json') };
}

test('new bots enable presence notifications without changing legacy or explicit preferences', async (t) => {
  const paths = await local(t);
  const existing = [
    legacyBot,
    { ...legacyBot, botAppId: 'disabled-notices', presenceNotificationsEnabled: false },
    { ...legacyBot, botAppId: 'enabled-notices', presenceNotificationsEnabled: true },
  ];
  await writeFile(paths.botsPath, JSON.stringify({ version: 1, bots: existing }));
  const backend = new JsonBackend(paths);
  await backend.init();
  const repo = new BotsRepo(backend);
  await repo.init();
  const before = await backend.loadBots();
  const created = await repo.create({ ...legacyBot, botAppId: 'new-bot' });
  assert.equal(created.presenceNotificationsEnabled, true);
  assert.deepEqual((await backend.loadBots()).filter((row) => row.botAppId !== 'new-bot'), before);
  const reopened = new BotsRepo(new JsonBackend(paths));
  await reopened.init();
  for (const [id, enabled] of [['bot', false], ['disabled-notices', false], ['enabled-notices', true], ['new-bot', true]]) {
    assert.equal(reopened.getByBotAppId(id).presenceNotificationsEnabled, enabled);
  }
  await reopened.setPresenceNotificationsEnabled('new-bot', false, reopened.getByBotAppId('new-bot').revision);
  await reopened.reload();
  assert.equal(reopened.getByBotAppId('new-bot').presenceNotificationsEnabled, false);
});

test('legacy JSON bot defaults off; preference and latest baseline persist independently', async (t) => {
  const paths = await local(t);
  await writeFile(paths.botsPath, JSON.stringify({ version: 1, bots: [legacyBot] }));
  const backend = new JsonBackend(paths);
  await backend.init();
  assert.deepEqual(await backend.loadPresenceStates(), []);
  const repo = new BotsRepo(backend);
  await repo.init();
  assert.equal(repo.getByBotAppId('bot').presenceNotificationsEnabled, false);
  const revision = repo.getByBotAppId('bot').revision;
  await backend.savePresenceState({ botAppId: 'bot', state: 'online', confirmedAt: 10 });
  assert.equal((await backend.loadBots())[0].revision, revision);
  const saved = await repo.setPresenceNotificationsEnabled('bot', true, revision);
  await assert.rejects(repo.setPresenceNotificationsEnabled('bot', false, revision), BotRevisionConflictError);
  await backend.savePresenceState({ botAppId: 'bot', state: 'offline', confirmedAt: 20 });
  const reopened = new JsonBackend(paths);
  const otherRepo = new BotsRepo(reopened);
  await otherRepo.init();
  assert.equal(otherRepo.getByBotAppId('bot').presenceNotificationsEnabled, true);
  assert.equal(otherRepo.getByBotAppId('bot').revision, saved.revision);
  assert.deepEqual(await reopened.loadPresenceStates(), [{ botAppId: 'bot', state: 'offline', confirmedAt: 20 }]);
  await backend.upsertBot({ ...legacyBot, botAppId: 'other-bot' });
  await backend.deleteBot('other-bot');
  assert.deepEqual(await backend.loadPresenceStates(), [{ botAppId: 'bot', state: 'offline', confirmedAt: 20 }]);
  const raw = JSON.parse(await readFile(paths.botsPath, 'utf8'));
  assert.equal(raw.bots.length, 1);
  assert.equal(raw.presenceStates.length, 1);
});

test('both baseline backends reject invalid states and timestamps without writes', async (t) => {
  const json = new JsonBackend(await local(t));
  await json.init();
  const table = new TableBackend({ endpoint: 'https://example.table.core.windows.net', tableName: 'registrytest1' });
  let writes = 0;
  table.client = { upsertEntity: async () => { writes++; } };
  for (const backend of [json, table]) {
    for (const bad of [
      { state: 'pending' }, { state: '' }, { confirmedAt: NaN },
      { confirmedAt: Infinity }, { confirmedAt: '20' }, { confirmedAt: null },
      { botAppId: '' }, { botAppId: 'bot/other' },
    ]) {
      await assert.rejects(
        backend.savePresenceState({ botAppId: 'bot', state: 'online', confirmedAt: 10, ...bad }),
        /invalid presence state/,
      );
    }
  }
  assert.equal(writes, 0);
  assert.deepEqual(await json.loadPresenceStates(), []);
});

test('Table baseline replaces one presence row without touching bot policy or shared notes', async () => {
  const backend = new TableBackend({
    endpoint: 'https://example.table.core.windows.net', tableName: 'registrytest1', notesTableName: 'registry',
  });
  const rows = new Map();
  const calls = [];
  backend.client = {
    upsertEntity: async (entity, mode) => {
      calls.push({ entity, mode });
      rows.set(`${entity.partitionKey}:${entity.rowKey}`, { ...entity });
      return { etag: 'e1' };
    },
    listEntities: ({ queryOptions }) => ({
      async *[Symbol.asyncIterator]() {
        const partition = queryOptions.filter.match(/PartitionKey eq '([^']+)'/)[1];
        for (const row of rows.values()) if (row.partitionKey === partition) yield { ...row, etag: 'e1' };
      },
    }),
  };
  backend.notesClient = { upsertEntity: () => { throw new Error('must not touch shared notes'); } };
  await backend.upsertBot(legacyBot);
  assert.equal((await backend.loadBots())[0].presenceNotificationsEnabled, false);
  await backend.upsertBot({ ...legacyBot, presenceNotificationsEnabled: true });
  const botBefore = structuredClone(rows.get('bot:bot'));
  await backend.savePresenceState({ botAppId: 'bot', state: 'online', confirmedAt: 1_800_000_000_001 });
  await backend.savePresenceState({ botAppId: 'bot', state: 'offline', confirmedAt: 1_800_000_000_002 });
  assert.equal(rows.size, 2);
  assert.deepEqual(rows.get('bot:bot'), botBefore);
  assert.equal((await backend.loadBots())[0].presenceNotificationsEnabled, true);
  assert.deepEqual(await backend.loadPresenceStates(), [{
    botAppId: 'bot', state: 'offline', confirmedAt: 1_800_000_000_002,
  }]);
  assert.deepEqual(calls.at(-1), {
    mode: 'Replace',
    entity: { partitionKey: 'presence', rowKey: 'bot', state: 'offline', confirmedAt: 1_800_000_000_002 },
  });
  rows.set('presence:broken', { partitionKey: 'presence', rowKey: 'broken', state: 'online', confirmedAt: NaN });
  await assert.rejects(backend.loadPresenceStates(), /invalid presence state/);
});

test('bot preference rejects a backend revision conflict without modifying its cached value', async () => {
  const repo = new BotsRepo({
    describe: () => 'isolated-test',
    loadBots: async () => [{ ...legacyBot, revision: 'e1' }],
    upsertBot: async () => { throw Object.assign(new Error('changed'), { statusCode: 412 }); },
  });
  await repo.init();
  await assert.rejects(repo.setPresenceNotificationsEnabled('bot', true, 'e1'), BotRevisionConflictError);
  assert.equal(repo.getByBotAppId('bot').presenceNotificationsEnabled, false);
  assert.equal(repo.getByBotAppId('bot').revision, 'e1');
});

for (const newerRevision of [false, true]) {
  test(`presence save reconciles a concurrent reload${newerRevision ? ' without overwriting a newer revision' : ''}`, async () => {
    let durable = { ...legacyBot, presenceNotificationsEnabled: false, revision: 'e1' };
    let releaseWrite;
    let releaseResponse;
    let wrote;
    const allowWrite = new Promise((resolve) => { releaseWrite = resolve; });
    const allowResponse = new Promise((resolve) => { releaseResponse = resolve; });
    const written = new Promise((resolve) => { wrote = resolve; });
    const repo = new BotsRepo({
      describe: () => 'isolated-race-test',
      loadBots: async () => [structuredClone(durable)],
      upsertBot: async (row) => {
        await allowWrite;
        durable = { ...row, revision: 'e2' };
        wrote();
        await allowResponse;
        return 'e2';
      },
    });
    await repo.init();
    const saving = repo.setPresenceNotificationsEnabled('bot', true, 'e1');
    await repo.reload();
    releaseWrite();
    await written;
    if (newerRevision) {
      durable = { ...durable, presenceNotificationsEnabled: false, revision: 'e3', updatedAt: durable.updatedAt + 1 };
      await repo.reload();
    }
    releaseResponse();
    const saved = await saving;
    assert.equal(saved.presenceNotificationsEnabled, true);
    assert.equal(saved.revision, 'e2');
    assert.equal(repo.getByBotAppId('bot').presenceNotificationsEnabled, durable.presenceNotificationsEnabled);
    assert.equal(repo.getByBotAppId('bot').revision, durable.revision);
  });
}

test('preference API fresh reload retrieves saved state without changing global reload semantics', async () => {
  let durable = { ...legacyBot, presenceNotificationsEnabled: false, revision: 'e1' };
  let holdReload = false;
  let releaseReload;
  const allowReload = new Promise((resolve) => { releaseReload = resolve; });
  const repo = new BotsRepo({
    describe: () => 'isolated-late-reload-test',
    loadBots: async () => {
      const snapshot = [structuredClone(durable)];
      if (holdReload) await allowReload;
      return snapshot;
    },
    upsertBot: async (row) => {
      durable = { ...row, revision: 'e2' };
      return 'e2';
    },
  });
  await repo.init();
  holdReload = true;
  const staleReload = repo.reload();
  await repo.setPresenceNotificationsEnabled('bot', true, 'e1');
  assert.equal(repo.getByBotAppId('bot').presenceNotificationsEnabled, true);
  assert.equal(repo.getByBotAppId('bot').revision, 'e2');
  releaseReload();
  await staleReload;
  holdReload = false;
  await repo.reload();
  assert.equal(repo.getByBotAppId('bot').presenceNotificationsEnabled, true);
  assert.equal(repo.getByBotAppId('bot').revision, 'e2');
  holdReload = false;
  durable = { ...durable, presenceNotificationsEnabled: false, revision: 'e3', updatedAt: durable.updatedAt + 1 };
  await repo.reload();
  assert.equal(repo.getByBotAppId('bot').presenceNotificationsEnabled, false);
  assert.equal(repo.getByBotAppId('bot').revision, 'e3');
});

test('presence preference writes do not retry or modify another bot authorization reload', async () => {
  let durable = [
    { ...legacyBot, presenceNotificationsEnabled: false, revision: 'e1' },
    { ...legacyBot, botAppId: 'other-bot', revision: 'other-e1' },
  ];
  let reads = 0;
  let releaseReload;
  const allowReload = new Promise((resolve) => { releaseReload = resolve; });
  const repo = new BotsRepo({
    describe: () => 'isolated-policy-reload-test',
    loadBots: async () => {
      reads++;
      const snapshot = structuredClone(durable);
      if (reads === 2) await allowReload;
      return snapshot;
    },
    upsertBot: async (row) => {
      durable[0] = { ...row, revision: 'e2' };
      return 'e2';
    },
  });
  await repo.init();
  durable[1] = { ...durable[1], status: 'disabled', ownerOid: 'new-owner', revision: 'other-e2' };
  const reloading = repo.reload();
  await repo.setPresenceNotificationsEnabled('bot', true, 'e1');
  releaseReload();
  await reloading;
  assert.equal(reads, 2);
  assert.equal(repo.getByBotAppId('other-bot').status, 'disabled');
  assert.equal(repo.getByBotAppId('other-bot').ownerOid, 'new-owner');
  assert.equal(repo.getByBotAppId('other-bot').revision, 'other-e2');
});

test('local admin gate defaults off and fresh getter bypasses worker cache; old writers preserve it', async (t) => {
  const { dir, settingsPath } = await local(t);
  await writeFile(join(dir, 'admin-settings.json'), JSON.stringify({
    version: 1, revision: 1, agentAuthMode: 'legacy', botOfflineAutoReply: 'Offline.',
  }));
  const first = AdminSettingsStore.local(settingsPath);
  const second = AdminSettingsStore.local(settingsPath);
  await first.init(async () => false);
  await second.init(async () => false);
  assert.equal(first.getCached().presenceNotificationsEnabled, false);
  const enabled = await first.update({
    agentAuthMode: 'legacy', botOfflineAutoReply: 'Offline.', presenceNotificationsEnabled: true,
  }, first.getCached().revision);
  assert.equal(second.getCached().presenceNotificationsEnabled, false);
  assert.equal(await second.readPresenceNotificationsEnabled(), true);
  const preserved = await second.update({
    agentAuthMode: 'legacy', botOfflineAutoReply: 'Changed.',
  }, enabled.revision);
  assert.equal(preserved.presenceNotificationsEnabled, true);
  await assert.rejects(first.update({
    agentAuthMode: 'legacy', botOfflineAutoReply: 'Stale.', presenceNotificationsEnabled: false,
  }, enabled.revision), AdminSettingsConflictError);
  await first.update({
    agentAuthMode: 'legacy', botOfflineAutoReply: 'Changed.', presenceNotificationsEnabled: false,
  }, preserved.revision);
  assert.equal(second.getCached().presenceNotificationsEnabled, true);
  assert.equal(await second.readPresenceNotificationsEnabled(), false);
  await assert.rejects(first.update({
    agentAuthMode: 'legacy', botOfflineAutoReply: 'Changed.', presenceNotificationsEnabled: 'yes',
  }, first.getCached().revision), /must be enabled or disabled/);
});

test('new admin settings persist the default true gate (local and Table)', async (t) => {
  const { dir, settingsPath } = await local(t);
  const store = AdminSettingsStore.local(settingsPath);
  await store.init(async () => false);
  assert.equal(await store.readPresenceNotificationsEnabled(), true);
  const raw = JSON.parse(await readFile(join(dir, 'admin-settings.json'), 'utf8'));
  assert.equal(raw.presenceNotificationsEnabled, true);

  let created = null;
  let manifestHead = null;
  const table = {
    getEntity: async (partition) => {
      if (partition === 'manifestTemplates') {
        if (!manifestHead) throw Object.assign(new Error('not found'), { statusCode: 404 });
        return { ...manifestHead };
      }
      if (!created) throw Object.assign(new Error('not found'), { statusCode: 404 });
      return { ...created };
    },
    createEntity: async (entity) => {
      if (entity.partitionKey === 'manifestTemplates') {
        if (entity.rowKey === 'active') manifestHead = { ...entity, etag: 'm1' };
        return { etag: 'm1' };
      }
      created = { ...entity, etag: 'e1' };
      return { etag: 'e1' };
    },
  };
  const tableStore = new AdminSettingsStore({ table });
  await tableStore.init(async () => false);
  assert.equal(created.presenceNotificationsEnabled, true);
  assert.equal(await tableStore.readPresenceNotificationsEnabled(), true);
});

test('Table admin gate defaults false on legacy rows and preserves existing ETag semantics', async () => {
  let entity = { agentAuthMode: 'legacy', botOfflineAutoReply: 'Offline.', etag: 'e1' };
  const calls = [];
  const table = {
    getEntity: async partition => partition === 'manifestTemplates'
      ? { activeVersionId: 'v-1.2.1', etag: 'm1' } : ({ ...entity }),
    updateEntity: async (next, mode, opts) => {
      calls.push({ next, mode, opts });
      if (opts.etag !== entity.etag) throw Object.assign(new Error('conflict'), { statusCode: 412 });
      entity = { ...next, etag: `e${Number(entity.etag.slice(1)) + 1}` };
      return { etag: entity.etag };
    },
  };
  const store = new AdminSettingsStore({ table });
  await store.init(async () => false);
  const initialRevision = store.getCached().revision;
  calls.length = 0;
  assert.equal(await store.readPresenceNotificationsEnabled(), false);
  await store.update({
    agentAuthMode: 'legacy', botOfflineAutoReply: 'Offline.', presenceNotificationsEnabled: true,
  }, initialRevision);
  assert.equal(await store.readPresenceNotificationsEnabled(), true);
  assert.equal(calls[0].mode, 'Replace');
  assert.deepEqual(calls[0].opts, { etag: initialRevision });
  await store.update({ agentAuthMode: 'legacy', botOfflineAutoReply: 'New.' }, store.getCached().revision);
  assert.equal(entity.presenceNotificationsEnabled, true);
  await assert.rejects(store.update({
    agentAuthMode: 'legacy', botOfflineAutoReply: 'Stale.', presenceNotificationsEnabled: false,
  }, 'e1'), AdminSettingsConflictError);
  entity = { ...entity, presenceNotificationsEnabled: false };
  assert.equal(store.getCached().presenceNotificationsEnabled, true);
  assert.equal(await store.readPresenceNotificationsEnabled(), false);
  table.getEntity = async () => { throw new Error('storage unavailable'); };
  await assert.rejects(store.readPresenceNotificationsEnabled(), /storage unavailable/);
});
