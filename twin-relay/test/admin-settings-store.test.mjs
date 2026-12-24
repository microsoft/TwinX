// Copyright (c) Microsoft Corporation.
// Licensed under the MIT License.

import assert from 'node:assert/strict';
import { mkdtemp, readFile, rm, writeFile } from 'node:fs/promises';
import { tmpdir } from 'node:os';
import { join } from 'node:path';
import test from 'node:test';

import {
  ADMIN_SETTINGS_PARTITION_KEY,
  ADMIN_SETTINGS_ROW_KEY,
  ADMIN_SETTINGS_TABLE_NAME,
  AdminSettingsConflictError,
  AdminSettingsStore,
  BOT_OFFLINE_AUTO_REPLY_MAX_LENGTH,
  normalizeBotOfflineAutoReply,
} from '../dist/portal/admin-settings.js';
import { DEFAULT_BOT_OFFLINE_AUTO_REPLY } from '../dist/relay/offline-notice.js';
import { DEFAULT_TEAMS_MANIFEST_TEMPLATE } from '../dist/portal/teams-manifest-template.js';

async function localStore(t) {
  const dir = await mkdtemp(join(tmpdir(), 'twin-admin-settings-'));
  t.after(() => rm(dir, { recursive: true, force: true }));
  const settingsPath = join(dir, 'portal-settings.json');
  const store = AdminSettingsStore.local(settingsPath);
  await store.init();
  return { dir, settingsPath, store };
}

test('admin settings initializes dedicated singleton with default offline reply', async (t) => {
  assert.equal(ADMIN_SETTINGS_TABLE_NAME, 'adminsettings');
  assert.equal(ADMIN_SETTINGS_PARTITION_KEY, 'portal');
  assert.equal(ADMIN_SETTINGS_ROW_KEY, 'settings');

  const { store } = await localStore(t);
  assert.equal(store.getCached().botOfflineAutoReply, DEFAULT_BOT_OFFLINE_AUTO_REPLY);
});

test('the previous generic offline default upgrades to the bot-name variable', async (t) => {
  const dir = await mkdtemp(join(tmpdir(), 'twin-admin-settings-offline-'));
  t.after(() => rm(dir, { recursive: true, force: true }));
  await writeFile(join(dir, 'admin-settings.json'), JSON.stringify({
    version: 1,
    revision: 1,
    botOfflineAutoReply: DEFAULT_BOT_OFFLINE_AUTO_REPLY.replace('{{twinName}}', 'This Twin'),
  }));
  const store = AdminSettingsStore.local(join(dir, 'portal-settings.json'));
  await store.init();
  assert.equal(store.getCached().botOfflineAutoReply, DEFAULT_BOT_OFFLINE_AUTO_REPLY);
});

test('offline reply persists with optimistic concurrency and durable reload', async (t) => {
  const { settingsPath, store: first } = await localStore(t);
  const second = AdminSettingsStore.local(settingsPath);
  await second.init();
  const original = first.getCached();
  const saved = await first.update({
    botOfflineAutoReply: 'Please retry later.',
  }, original.revision);

  await assert.rejects(() => second.update({
    botOfflineAutoReply: 'Stale.',
  }, original.revision), AdminSettingsConflictError);
  assert.deepEqual(await second.reload(true), saved);
});

test('enrollment switches persist independently, survive old callers and reject invalid values', async t => {
  const { store, settingsPath } = await localStore(t);
  const original = store.getCached();
  const saved = await store.update({ ...original, creatorSelfEnrollmentEnabled: true, peerSelfEnrollmentEnabled: false }, original.revision);
  await assert.rejects(() => store.update({ ...saved, peerSelfEnrollmentEnabled: 'yes' }, saved.revision), /enabled or disabled/);
  await assert.rejects(() => store.update({ ...saved, peerSelfEnrollmentEnabled: true }, original.revision), AdminSettingsConflictError);
  const other = AdminSettingsStore.local(settingsPath);
  await other.init();
  const reread = await other.reload(true);
  assert.equal(reread.creatorSelfEnrollmentEnabled, true);
  assert.equal(reread.peerSelfEnrollmentEnabled, false);
  const preserved = await other.update({ botOfflineAutoReply: reread.botOfflineAutoReply }, reread.revision);
  assert.equal(preserved.creatorSelfEnrollmentEnabled, true);
  assert.equal(preserved.peerSelfEnrollmentEnabled, false);
});

test('legacy Creator environment state seeds new settings but cannot override a saved false', async t => {
  const previous = process.env.TWIN_CREATOR_SELF_ENROLLMENT_ENABLED;
  process.env.TWIN_CREATOR_SELF_ENROLLMENT_ENABLED = 'true';
  try {
    const { store, settingsPath } = await localStore(t);
    assert.equal(store.getCached().creatorSelfEnrollmentEnabled, true);
    const initial = store.getCached();
    await store.update({ ...initial, creatorSelfEnrollmentEnabled: false }, initial.revision);
    const reopened = AdminSettingsStore.local(settingsPath);
    await reopened.init();
    assert.equal(reopened.getCached().creatorSelfEnrollmentEnabled, false);
  } finally {
    if (previous === undefined) delete process.env.TWIN_CREATOR_SELF_ENROLLMENT_ENABLED;
    else process.env.TWIN_CREATOR_SELF_ENROLLMENT_ENABLED = previous;
  }
});

test('Connector fallback defaults off, persists, and bypasses another worker cache', async t => {
  const { settingsPath, store } = await localStore(t);
  const other = AdminSettingsStore.local(settingsPath);
  await other.init();
  assert.equal(await other.readConnectorFallbackEnabled(), false);
  const enabled = await store.update({ ...store.getCached(), connectorFallbackEnabled: true }, store.getCached().revision);
  assert.equal(other.getCached().connectorFallbackEnabled, false);
  assert.equal(await other.readConnectorFallbackEnabled(), true);
  const olderSave = await other.update({
    botOfflineAutoReply: enabled.botOfflineAutoReply,
  }, enabled.revision);
  assert.equal(olderSave.connectorFallbackEnabled, true);
  await assert.rejects(store.update({ ...olderSave, connectorFallbackEnabled: 'on' }, olderSave.revision),
    /Connector fallback must be enabled or disabled/);
  await store.update({ ...olderSave, connectorFallbackEnabled: false }, olderSave.revision);
  assert.equal(await other.readConnectorFallbackEnabled(), false);
});

test('Peer rate policy defaults on at sixty, persists, preserves omitted fields and bypasses stale caches', async t => {
  const { dir, settingsPath, store } = await localStore(t);
  const other = AdminSettingsStore.local(settingsPath);
  await other.init(async () => false);
  assert.deepEqual(await store.readPeerMessageRateLimit(), { enabled: true, perHour: 60 });
  const raw = JSON.parse(await readFile(join(dir, 'admin-settings.json'), 'utf8'));
  assert.equal(raw.peerMessageRateLimitEnabled, true);
  assert.equal(raw.peerMessageRateLimitPerHour, 60);
  const saved = await store.update({
    ...store.getCached(), peerMessageRateLimitEnabled: false, peerMessageRateLimitPerHour: 90,
  }, store.getCached().revision);
  assert.equal(other.getCached().peerMessageRateLimitEnabled, true);
  assert.deepEqual(await other.readPeerMessageRateLimit(), { enabled: false, perHour: 90 });
  const olderSave = await other.update({
    agentAuthMode: saved.agentAuthMode, botOfflineAutoReply: saved.botOfflineAutoReply,
  }, saved.revision);
  assert.equal(olderSave.peerMessageRateLimitEnabled, false);
  assert.equal(olderSave.peerMessageRateLimitPerHour, 90);
  for (const invalid of [0, -1, 1.5, '60', null, [], NaN, Infinity, Number.MAX_SAFE_INTEGER + 1]) {
    await assert.rejects(store.update({ ...olderSave, peerMessageRateLimitPerHour: invalid }, olderSave.revision),
      /Peer message rate limit must be a positive safe integer/);
  }
  await assert.rejects(store.update({ ...olderSave, peerMessageRateLimitEnabled: 'off' }, olderSave.revision),
    /Peer message rate limiting must be enabled or disabled/);
  assert.deepEqual(await store.readPeerMessageRateLimit(), { enabled: false, perHour: 90 });
  const reopened = AdminSettingsStore.local(settingsPath);
  await reopened.init(async () => false);
  assert.deepEqual(await reopened.readPeerMessageRateLimit(), { enabled: false, perHour: 90 });
});

test('older cloud settings default the Peer rate policy and fresh reads surface storage failures', async () => {
  let entity = { agentAuthMode: 'legacy', botOfflineAutoReply: 'Offline.', etag: '1' };
  const table = { async getEntity() { return { ...entity }; } };
  const store = new AdminSettingsStore({ table });
  assert.deepEqual(await store.readPeerMessageRateLimit(), { enabled: true, perHour: 60 });
  entity = { ...entity, peerMessageRateLimitEnabled: false, peerMessageRateLimitPerHour: 120 };
  assert.deepEqual(await store.readPeerMessageRateLimit(), { enabled: false, perHour: 120 });
  table.getEntity = async () => { throw new Error('rate policy storage unavailable'); };
  await assert.rejects(store.readPeerMessageRateLimit(), /rate policy storage unavailable/);
});

test('cloud Connector policy reads use a fresh narrow point read and surface storage failures', async () => {
  let enabled = false;
  const table = {
    async getEntity(partition, row, options) {
      assert.equal(partition, ADMIN_SETTINGS_PARTITION_KEY);
      assert.equal(row, ADMIN_SETTINGS_ROW_KEY);
      assert.deepEqual(options.queryOptions.select, ['connectorFallbackEnabled']);
      return { connectorFallbackEnabled: enabled };
    },
  };
  const store = new AdminSettingsStore({ table });
  assert.equal(await store.readConnectorFallbackEnabled(), false);
  enabled = true;
  assert.equal(await store.readConnectorFallbackEnabled(), true);
  table.getEntity = async () => { throw new Error('storage read failed'); };
  await assert.rejects(store.readConnectorFallbackEnabled(), /storage read failed/);
});

test('manifest default is persisted once; older saves and fresh workers preserve admin edits', async t => {
  const { dir, settingsPath, store } = await localStore(t);
  const path = join(dir, 'admin-settings.json');
  assert.equal(JSON.parse(await readFile(path, 'utf8')).teamsManifestTemplate, DEFAULT_TEAMS_MANIFEST_TEMPLATE);
  const template = JSON.parse(DEFAULT_TEAMS_MANIFEST_TEMPLATE);
  template.version = '2.0.0';
  template.description.full = 'Admin custom template for {{displayName}}';
  const saved = store.getCached();
  const originalHead = await store.manifestVersions.head();
  const version = await store.manifestVersions.save({ template: JSON.stringify(template), label: 'Custom template' }, 'admin');
  assert.equal(await store.readTeamsManifestTemplate(), DEFAULT_TEAMS_MANIFEST_TEMPLATE, 'saving does not activate');
  await store.manifestVersions.activate(version.id, originalHead.revision);
  await store.update({
    agentAuthMode: saved.agentAuthMode, botOfflineAutoReply: 'Older client changes only this.',
  }, saved.revision);
  const reopened = AdminSettingsStore.local(settingsPath);
  await reopened.init(async () => false);
  assert.equal(JSON.parse(await reopened.readTeamsManifestTemplate()).version, '2.0.0');
  await reopened.manifestVersions.activate(originalHead.activeVersionId, (await reopened.manifestVersions.head()).revision);
  assert.equal(await store.readTeamsManifestTemplate(), DEFAULT_TEAMS_MANIFEST_TEMPLATE, 'downloads bypass the other worker cache');
  await assert.rejects(store.update({ ...saved, teamsManifestTemplate: '{}' }, store.getCached().revision));
});

test('existing cloud settings seed the missing template using ETag without changing other values', async () => {
  let entity = {
    partitionKey: ADMIN_SETTINGS_PARTITION_KEY, rowKey: ADMIN_SETTINGS_ROW_KEY, etag: '1',
    agentAuthMode: 'byBot', botOfflineAutoReply: 'Custom offline reply',
    presenceNotificationsEnabled: true, presenceRetentionDays: 20, presenceMaxRecordsPerBot: 321,
  };
  let writes = 0;
  const manifestRows = new Map();
  const table = {
    async getEntity(partition, row) {
      if (partition !== 'manifestTemplates') return { ...entity };
      if (!manifestRows.has(row)) throw Object.assign(new Error('not found'), { statusCode: 404 });
      return { ...manifestRows.get(row) };
    },
    async createEntity(value) {
      if (manifestRows.has(value.rowKey)) throw Object.assign(new Error('exists'), { statusCode: 409 });
      manifestRows.set(value.rowKey, { ...value, etag: 'm1' });
    },
    async updateEntity(value, mode, options) {
      assert.equal(mode, 'Replace');
      assert.equal(options.etag, entity.etag);
      writes++;
      entity = { ...value, etag: String(writes + 1) };
      return { etag: entity.etag };
    },
  };
  const store = new AdminSettingsStore({ table });
  await store.init();
  assert.equal(writes, 1);
  assert.equal(entity.teamsManifestTemplate, DEFAULT_TEAMS_MANIFEST_TEMPLATE);
  assert.equal(entity.botOfflineAutoReply, 'Custom offline reply');
  assert.equal(entity.presenceNotificationsEnabled, true);
  assert.equal(entity.presenceRetentionDays, 20);
  assert.equal(entity.peerMessageRateLimitEnabled, true);
  assert.equal(entity.peerMessageRateLimitPerHour, 60);
  await new AdminSettingsStore({ table }).init();
  assert.equal(writes, 1);
});

test('offline reply validation preserves line breaks and rejects unsafe input', () => {
  assert.equal(normalizeBotOfflineAutoReply('  first\r\nsecond  '), 'first\nsecond');
  for (const bad of ['', 'bad\u0000text', 'x'.repeat(BOT_OFFLINE_AUTO_REPLY_MAX_LENGTH + 1)]) {
    assert.throws(() => normalizeBotOfflineAutoReply(bad));
  }
});

test('peerTeamsMessageIdEnabled defaults to false, persists updates, and is preserved when omitted', async () => {
  const dir = await mkdtemp(join(tmpdir(), 'twin-admin-peer-tid-'));
  try {
    const store = AdminSettingsStore.local(join(dir, 'settings.json'));
    await store.init();
    assert.equal(await store.readPeerTeamsMessageIdEnabled(), false);

    const initial = store.getCached();
    const enabled = await store.update({ ...initial, peerTeamsMessageIdEnabled: true }, initial.revision);
    assert.equal(enabled.peerTeamsMessageIdEnabled, true);
    assert.equal(await store.readPeerTeamsMessageIdEnabled(), true);

    // Omitting peerTeamsMessageIdEnabled (older caller) preserves the persisted value.
    const { peerTeamsMessageIdEnabled: _omitted, ...legacyInput } = enabled;
    const preserved = await store.update(legacyInput, enabled.revision);
    assert.equal(preserved.peerTeamsMessageIdEnabled, true);
  } finally {
    await rm(dir, { recursive: true, force: true });
  }
});
